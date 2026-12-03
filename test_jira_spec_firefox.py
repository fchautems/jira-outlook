import json
import tempfile
import threading
import unittest
from http.server import HTTPServer
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from unittest.mock import patch

import jira_web as web

SITE = 'https://docs.example.invalid'
SPEC = SITE + '/demo/wcservice/api/node/content/workspace/SpacesStore/12345678-1234-4234-8234-123456789abc/Spécification.doc'


class FirefoxTest(unittest.TestCase):
    def test_firefox_network_is_allowed_only_to_the_local_app_on_spec_views(self):
        class HeadersOnly:
            def __init__(self, path):
                self.path = path
                self.headers = {}
                self.wfile = type('Buffer', (), {'write': lambda *a: None})()
            def send_response(self, status):
                pass
            def send_header(self, key, value):
                self.headers[key] = value
            def end_headers(self):
                pass

        for path in ('/specifications', '/spec-batch', '/spec-import', '/spec-firefox-result', '/table'):
            handler = HeadersOnly(path)
            web.Handler.response(handler, b'fixture')
            csp = handler.headers['Content-Security-Policy']
            self.assertIn("default-src 'none'", csp)
            if path == '/table':
                self.assertNotIn('connect-src', csp)
            else:
                self.assertIn("connect-src 'self'", csp)
                self.assertNotIn('https:', csp)

    def test_firefox_launcher_opens_the_requested_tab_without_falling_back_to_edge(self):
        url = 'http://127.0.0.1:9876/specifications'
        with tempfile.TemporaryDirectory() as tmp, patch.dict('os.environ', {'ProgramFiles':tmp}, clear=True):
            exe = Path(tmp) / 'Mozilla Firefox' / 'firefox.exe'
            exe.parent.mkdir()
            exe.touch()
            with patch('jira_web.subprocess.Popen') as start:
                self.assertTrue(web.open_in_firefox(url))
                start.assert_called_once_with([str(exe), '-new-tab', url])
            with patch('jira_web.subprocess.Popen', side_effect=OSError):
                self.assertFalse(web.open_in_firefox(url))

    def test_browser_batch_through_authenticated_loopback_api(self):
        class FakeJira:
            url = 'https://jira.example.invalid'
            def comments(self, key, allow_structured):
                return [{'body':f'[Document|{SPEC}]', 'id':'12'}]
            def specification_metadata(self, key):
                return web.SpecificationMetadata('Projet fictif', ('V1',), 'Exemple', 'Description')
        class Handler(web.Handler):
            pilot = web.Pilot(jira_factory=FakeJira, outlook_factory=lambda: self.fail('Outlook touched'))

        with tempfile.TemporaryDirectory() as tmp, HTTPServer(('127.0.0.1', 0), Handler) as server:
            Handler.spec_state = Path(tmp) / 'state.json'
            Handler.spec_root = Path(tmp) / 'Spécifications'
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            base = f'http://127.0.0.1:{server.server_port}'
            def request(route, args=None):
                req = Request(base + route, data=urlencode(args).encode() if args is not None else None)
                with urlopen(req, timeout=5) as response:
                    content = response.read()
                    return json.loads(content) if response.headers.get_content_type() == 'application/json' else content.decode()
            try:
                csrf = Handler.csrf
                page = request('/specifications', {'csrf':csrf, 'tickets':'ABC-1'})
                self.assertIn('jira-firefox-bridge', page)
                self.assertIn('<h3>Télécharger avec Firefox</h3>', page)
                self.assertIn('Jira Outlook – Télécharger le lot</strong>', page)
                self.assertLess(page.index('<h3>Télécharger avec Firefox</h3>'), page.index('Autres modes de téléchargement'))
                self.assertIn('<details class="spec-other-modes"><summary>Autres modes de téléchargement (dont Edge)', page)
                common = {'csrf':csrf, 'nonce':Handler.spec_run.nonce}
                for params in ({'server':SITE}, dict(common, server='https://wrong.example.invalid')):
                    with self.assertRaises(HTTPError):
                        request('/spec-firefox-plan', params)
                plan = request('/spec-firefox-plan', dict(common, server=SITE))
                self.assertEqual(len(plan['jobs']), 1)
                job = plan['jobs'][0]
                self.assertIn('Sp%C3%A9cification.doc', job['url'])
                args = dict(common, batch=plan['token'], index=0, mime='application/msword', final_url=job['url'])
                with self.assertRaises(HTTPError):
                    request('/spec-firefox-file', dict(args, batch='not-valid'))
                source = Path(tmp) / 'Downloads' / job['filename']
                source.parent.mkdir(parents=True)
                source.write_bytes(b'\xd0\xcf\x11\xe0 fake Word file')
                rs = request('/spec-firefox-file', dict(args, filename=str(source)))
                self.assertTrue(rs['classified'])
                self.assertEqual((Handler.spec_root / 'V1/Projet fictif/ABC-1/Spécification.doc').read_bytes(),
                                 source.read_bytes())
                with self.assertRaises(HTTPError):
                    request('/spec-firefox-file', dict(args, filename=str(source)))
                self.assertIn('1 fichier(s) classé(s)', request('/spec-firefox-finish', dict(common, batch=plan['token']))['message'])
                self.assertIn('1 fichier(s) classé(s)', request('/spec-firefox-result'))

                plan = request('/spec-firefox-plan', dict(common, server=SITE))
                unrelated = Path(tmp) / 'secret.doc'
                unrelated.write_bytes(b'do not touch')
                msg = request('/spec-firefox-file', dict(args, batch=plan['token'], filename=str(unrelated)))
                self.assertFalse(msg['classified'])
                self.assertTrue(unrelated.exists())
            finally:
                server.shutdown()
                thread.join(3)


if __name__ == '__main__':
    unittest.main()
