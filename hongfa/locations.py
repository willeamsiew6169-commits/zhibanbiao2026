"""Validate the Google Maps URLs accepted by location management."""
import re
from urllib.parse import unquote, urlsplit


def valid_maps_url(value):
    if not value or len(value) > 1000 or re.search(r'[\s\\\x00-\x1f\x7f]', value):
        return False
    try:
        url = urlsplit(value)
        host = url.hostname or ''
        if url.scheme != 'https' or url.username is not None or url.password is not None or url.port not in (None, 443):
            return False
    except ValueError:
        return False
    path = unquote(url.path)
    if '\\' in path or any(part in ('.', '..') for part in path.split('/')):
        return False
    if host == 'maps.app.goo.gl':
        return bool(re.fullmatch(r'/[A-Za-z0-9_-]+/?', url.path))
    if host == 'goo.gl':
        return bool(re.fullmatch(r'/maps/[A-Za-z0-9_-]+/?', url.path))
    google = r'google\.(?:com(?:\.my|\.sg|\.au)?|my|sg|co\.uk|co\.jp|de|fr|ca)'
    if re.fullmatch(r'maps\.' + google, host):
        return url.path in ('', '/') or url.path == '/maps' or url.path.startswith('/maps/')
    return bool(re.fullmatch(r'(?:www\.)?' + google, host)
                and (url.path == '/maps' or url.path.startswith('/maps/')))
