"""Optional, explicit proxy for the pilot's read-only Wayback requests."""
import atexit
import os
import signal
import ssl
import threading
from contextlib import ExitStack, contextmanager
from functools import cache


@cache
def _client(proxy):
    try:
        import httpx
    except ImportError:
        raise ValueError('install tools/mtm/requirements.txt to use MTM_WAYBACK_PROXY') from None
    try:
        client = httpx.Client(proxy=proxy, verify=ssl.create_default_context(), trust_env=False,
                              limits=httpx.Limits(keepalive_expiry=90))
    except (ImportError, ValueError, httpx.InvalidURL):
        raise ValueError('check MTM_WAYBACK_PROXY and install tools/mtm/requirements.txt') from None
    atexit.register(client.close)
    return client


def proxy_client():
    proxy = os.environ.get('MTM_WAYBACK_PROXY')
    if not proxy:
        return None
    client = _client(proxy)
    client.cookies.clear()
    return client


@contextmanager
def proxy_stream(client, method, url, **options):
    """Bound connection setup, including SOCKS negotiation before HTTPX starts reading headers."""
    import httpx

    try:
        from socksio.exceptions import SOCKSError
    except ImportError:
        SOCKSError = ()

    def expired(signum, frame):
        raise httpx.ConnectTimeout('Wayback proxy handshake timed out')

    with ExitStack() as stack:
        guard = (hasattr(signal, 'setitimer') and threading.current_thread() is threading.main_thread()
                 and not signal.getitimer(signal.ITIMER_REAL)[0])
        if guard:
            previous = signal.signal(signal.SIGALRM, expired)
            signal.setitimer(signal.ITIMER_REAL, 45)
        try:
            response = stack.enter_context(client.stream(method, url, **options))
        except SOCKSError:
            raise httpx.ProxyError('Wayback SOCKS handshake failed') from None
        finally:
            if guard:
                signal.setitimer(signal.ITIMER_REAL, 0)
                signal.signal(signal.SIGALRM, previous)
        yield response
