"""Harbor agents that install without GitHub-hosted or vendor download scripts, for networks that cannot reach them.

Select one in a run config with "agent_import_path": "tools.mtm.agents:OpenClaw" or "tools.mtm.agents:ClaudeCode";
`python -m tools.mtm run` puts this checkout on Harbor's PYTHONPATH. Only install() differs from Harbor's agents.
Mirrors come from the agent environment (list the variables in agent_env): npm_config_registry for npm packages and
NODE_DIST_URL for Node.js releases (default https://nodejs.org/dist). Node.js and the agents install into /usr/local,
so the agent must run as root (the default for the task images). The claude-code package downloads a large native
binary; on a slow mirror raise the agent setup timeout (setup_timeout_sec).
"""
import shlex

# Harbor runs openclaw after `nvm use 22`, but openclaw releases since 2026.9.3 need Node 24 (2026.10.6: >=24.22.1),
# and every recent release accepts 24. The nvm stand-in below makes `nvm use 22` a no-op, so 24 is what runs.
NODE_MAJOR = 24


def node_install(major=NODE_MAJOR):
    """Install the newest Node.js <major> release tarball into /usr/local (checksum verified), plus a stand-in for nvm,
    so that Harbor's openclaw commands (`. ~/.nvm/nvm.sh && nvm use 22 && …`) run against it. The release comes from
    the dist index, not the latest-v<major>.x alias, which mirrors can leave stale."""
    return " ".join([
        "set -euo pipefail;",
        'dist="${NODE_DIST_URL:-https://nodejs.org/dist}";',
        'case "$(uname -m)" in x86_64) arch=x64 ;; aarch64) arch=arm64 ;; *) echo "unsupported CPU" >&2; exit 1 ;; esac;',
        'index=$(curl -fsSL --retry 5 "$dist/index.tab");',
        f'version=$(printf "%s\\n" "$index" | awk -v p=v{major}. -v f="linux-$arch" '
        "'!v && index($1, p) == 1 && index(\",\" $3 \",\", \",\" f \",\") {v = $1} END {print v}');",
        f'[ -n "$version" ] || {{ echo "no Node.js {major} release for linux-$arch" >&2; exit 1; }};',
        'name="node-$version-linux-$arch.tar.xz";',
        'line=$(curl -fsSL --retry 5 "$dist/$version/SHASUMS256.txt" | awk -v n="$name" \'$2 == n\');',
        '[ -n "$line" ] || { echo "no checksum for $name" >&2; exit 1; };',
        'curl -fsSL --retry 5 -o "/tmp/$name" "$dist/$version/$name";',
        '(cd /tmp && printf "%s\\n" "$line" | sha256sum -c -);',
        'tar -xJf "/tmp/$name" -C /usr/local --strip-components=1 && rm -f "/tmp/$name";',
        'mkdir -p "$HOME/.nvm" && printf "nvm() { :; }\\n" > "$HOME/.nvm/nvm.sh";',
        "node -v && npm -v",
    ])


def npm_install(package, version=None):
    """`npm install -g` with retries. Since npm 11.19 install scripts are skipped unless allowed, and the agent packages
    need their own (claude-code's postinstall places the `claude` binary), so the package's scripts are allowed."""
    return (f"npm install -g {shlex.quote(package + '@' + (version or 'latest'))} --allow-scripts={shlex.quote(package)} "
            "--fetch-retries=5 --fetch-retry-mintimeout=20000 --fetch-retry-maxtimeout=120000")


def openclaw_install(version=None):
    return f"set -euo pipefail; {npm_install('openclaw', version)} && openclaw --version"


def claude_code_install(version=None):
    return f"set -euo pipefail; {npm_install('@anthropic-ai/claude-code', version)} && claude --version"


try:
    from harbor.agents.installed.claude_code import ClaudeCode as _ClaudeCode
    from harbor.agents.installed.openclaw import OpenClaw as _OpenClaw
except ImportError:  # outside Harbor's environment (the offline tests); Harbor imports this module itself
    _ClaudeCode = _OpenClaw = None

SYSTEM_DEPENDENCIES = ("curl", "ca_certificates", "xz", "tar")

if _OpenClaw is not None:
    class OpenClaw(_OpenClaw):
        """Harbor's openclaw agent, with Node.js from a release tarball and openclaw from npm."""

        async def install(self, environment):
            await self.ensure_system_dependencies(environment, SYSTEM_DEPENDENCIES)
            for command in (node_install(), openclaw_install(self._version)):
                await self.exec_as_agent(environment, command=command, timeout_sec=self._install_exec_timeout_sec)

    class ClaudeCode(_ClaudeCode):
        """Harbor's claude-code agent, with Node.js from a release tarball (Debian's is too old, and its npm package
        pulls in a compiler toolchain) and claude-code from npm."""

        async def install(self, environment):
            if await self._installed_claude_satisfies_version(environment):
                return
            await self.ensure_system_dependencies(environment, SYSTEM_DEPENDENCIES + ("procps",))
            for command in (node_install(), claude_code_install(self._version)):
                await self.exec_as_agent(environment, command=command)
