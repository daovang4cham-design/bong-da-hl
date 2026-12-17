"""HTTP helpers with timeouts and retries. Responses are untrusted data."""
import logging
import time

import requests

log = logging.getLogger(__name__)

USER_AGENT = 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36'


class FetchError(RuntimeError):
    pass


def session():
    s = requests.Session()
    s.headers.update({'User-Agent': USER_AGENT, 'Accept-Language': 'en-US,en;q=0.9'})
    return s


def request_json(method, url, *, sess=None, retries=4, timeout=25, **kwargs):
    sess = sess or session()
    last = None
    for attempt in range(retries):
        try:
            response = sess.request(method, url, timeout=timeout, **kwargs)
            if response.status_code == 200:
                return response.json()
            last = FetchError(f'{url} -> HTTP {response.status_code}')
            log.warning('%s', last)
        except (requests.RequestException, ValueError) as exc:
            last = exc
            log.warning('request failed %s (%s/%s): %s', url, attempt + 1, retries, exc)
        time.sleep(1.2 * (attempt + 1))
    raise FetchError(f'failed {url}: {last}')


def request_text(url, *, sess=None, retries=4, timeout=40):
    sess = sess or session()
    last = None
    for attempt in range(retries):
        try:
            response = sess.get(url, timeout=timeout)
            if response.status_code == 200 and response.text:
                return response.text
            last = FetchError(f'{url} -> HTTP {response.status_code}')
            log.warning('%s', last)
        except requests.RequestException as exc:
            last = exc
            log.warning('request failed %s (%s/%s): %s', url, attempt + 1, retries, exc)
        time.sleep(1.2 * (attempt + 1))
    raise FetchError(f'failed {url}: {last}')
