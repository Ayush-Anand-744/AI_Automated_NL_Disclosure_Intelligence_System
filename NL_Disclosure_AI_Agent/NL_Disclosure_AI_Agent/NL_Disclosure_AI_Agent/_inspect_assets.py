import os
import sys
import re
from html.parser import HTMLParser
from urllib.parse import urljoin
import urllib.request

BASE = 'http://localhost:8502'
HTML_FILE = '_tmp_fetch.html'

if not os.path.exists(HTML_FILE):
    print('MISSING_HTML')
    sys.exit(2)

class AssetParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.urls = []
    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == 'script' and attrs.get('src'):
            self.urls.append(attrs['src'])
        if tag == 'link' and attrs.get('href'):
            self.urls.append(attrs['href'])
        if tag == 'img' and attrs.get('src'):
            self.urls.append(attrs['src'])

with open(HTML_FILE, 'r', encoding='utf-8', errors='ignore') as f:
    html = f.read()

print('HTML_LENGTH', len(html))
print('HTML_SNIPPET')
print(html[:1000])

if re.search(r'websocket|ws://|wss://|sockjs|_stcore', html, re.I):
    print('POSSIBLE_WS_REFERENCES')

parser = AssetParser()
parser.feed(html)

urls = set(urljoin(BASE, u) for u in parser.urls if u)
print('ASSET_COUNT', len(urls))
for u in sorted(urls):
    print('ASSET', u)

print('\nCHECKING_ASSETS')
for u in sorted(urls):
    try:
        req = urllib.request.Request(u, method='HEAD')
        with urllib.request.urlopen(req, timeout=5) as r:
            print('HEAD', u, r.status, r.getheader('Content-Type'), r.getheader('Content-Length'))
    except Exception as e:
        try:
            req2 = urllib.request.Request(u, method='GET')
            with urllib.request.urlopen(req2, timeout=5) as r:
                data = r.read(1024)
                print('GET', u, getattr(r, 'status', 'N/A'), r.getheader('Content-Type'), 'read', len(data))
        except Exception as e2:
            print('ERR', u, str(e2))

print('\nDONE')
