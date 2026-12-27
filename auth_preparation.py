"""Wait for site preparation without submitting or retrying credentials."""
import os
from pathlib import Path


def stopped():
    path = os.environ.get('EDI_STOP_FILE')
    return bool(path and Path(path).is_file())


def local_permission(page):
    try:
        state = page.evaluate("""async()=>{
          try {return (await navigator.permissions.query({name:'local-network-access'})).state;}
          catch (_) {return 'unknown';}
        }""")
        return state if state in ('granted', 'prompt', 'denied') else 'unknown'
    except Exception:
        return 'unknown'


def wait_ready(page, probe, *, notify=None, timeout=300):
    """Return (ready value, stage). Permission reads never grant browser access."""
    for second in range(timeout + 1):
        if stopped():
            return None, 'stopped'
        if page.is_closed() or not page.context.browser.is_connected():
            return None, 'browser_closed'
        try:
            ready = probe()
        except Exception:
            ready = None
        if ready:
            return ready, 'prepared'
        if second % 5 == 0:
            permission = local_permission(page)
            if permission == 'denied':
                return None, 'local_permission_denied'
            if notify and second % 30 == 0:
                notify('waiting_for_security_bridge', permission, second)
        if second == timeout:
            break
        try:
            page.wait_for_timeout(1000)
        except Exception:
            return None, 'browser_closed'
    return None, 'security_bridge_timeout'
