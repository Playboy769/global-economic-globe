"""HTTP with a size cap. Certificates are verified; only OpenSSL's extra-strict flag is off,
because several government sites use certificates without a Subject Key Identifier."""
import ssl, time
import requests
from requests.adapters import HTTPAdapter
from . import config as C


class _Adapter(HTTPAdapter):
    def init_poolmanager(self, *a, **k):
        ctx = ssl.create_default_context()
        ctx.verify_flags &= ~ssl.VERIFY_X509_STRICT
        super().init_poolmanager(*a, ssl_context=ctx, **k)


def session():
    s = requests.Session()
    s.headers['User-Agent'] = C.USER_AGENT
    s.mount('https://', _Adapter())
    return s


class TooBig(Exception):
    pass


def get(url, limit=C.MAX_BYTES, timeout=40, tries=2):
    if not url.lower().startswith(('http://', 'https://')): raise ValueError('not http: ' + url[:60])
    for n in range(tries):
        try:
            start = time.monotonic()
            with session() as s, s.get(url, timeout=(10, 25), stream=True) as r:
                r.raise_for_status()
                buf = bytearray()
                for part in r.iter_content(1 << 16):
                    buf += part
                    if len(buf) > limit: raise TooBig(f'over {limit:,} bytes')
                    if time.monotonic() - start > timeout: raise TimeoutError(f'over {timeout}s')
                r._content = bytes(buf)
                return r
        except (TooBig, TimeoutError): raise
        except requests.HTTPError as e:
            if e.response.status_code < 500 or n + 1 == tries: raise
        except requests.RequestException:
            if n + 1 == tries: raise
        time.sleep(1)
