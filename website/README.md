# MT-Marathon landing page

The header, footer and favicon use the [Qwen icon](https://github.com/QwenLM/Qwen-MM-Plugins/blob/1e7e34f493752ed8103cdd9a7fc2a86245389543/src/capabilities/video-edit/skill/assets/images/qwen-icon.svg) embedded in the HTML. The page and the repository README share the same banner.

## Local preview

From the repository root, run `bash website/site.sh` with Python 3 installed.
Open `http://127.0.0.1:8000/mt-marathon/` or set a different port with
`PORT=8080 bash website/site.sh`. The preview serves a snapshot. After edits,
press `Ctrl+C`, rerun the command, and reload the page.

To copy the same five files without starting a server, run
`bash website/site.sh /absolute/path/to/new-directory`. The parent directory must exist.

## Manual publication

Once the workflow is on the default branch, select **GitHub Actions** under
**Settings → Pages → Source**. To publish, open **Actions → Publish MT-Marathon
to GitHub Pages → Run workflow**, choose the reviewed branch, and confirm.
Pushes alone do not publish the site.
