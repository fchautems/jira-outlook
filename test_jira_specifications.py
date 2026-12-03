import tempfile
import threading
import unittest
from html import escape
from http.server import HTTPServer
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

import jira_web as web


class SpecificationTests(unittest.TestCase):
    def test_mixed_list_and_duplicates(self):
        raw = 'abc-42, https://jira.example.invalid/browse/XYZ-3\nABC-42 ; OPS_V2-7'
        self.assertEqual(web.specification_keys(raw), ['ABC-42', 'XYZ-3', 'OPS_V2-7'])
        with self.assertRaises(web.SafetyError):
            web.specification_keys('pas de numéro')
        with self.assertRaises(web.SafetyError):
            web.specification_keys(' '.join(f'ABC-{i}' for i in range(1, 202)))

    def test_wiki_html_and_plain_links(self):
        a = 'https://alfresco.example.invalid/share/page/document-details?nodeRef=aaa&foo=bar'
        b = 'https://docs.example.invalid/alfresco/service/open/file(1).pdf'
        raw = (f'[Spéc|{a}]\n<a href="{escape(a)}">Spéc</a>\n({b}). '
               'https://not-example.invalid/?x=alfresco '
               'https://alfresco.example.invalid@evil.invalid/bogus')
        self.assertEqual(web.alfresco_links(raw), [a, b])

    def test_quick_share_and_digital_workspace_on_neutral_hosts(self):
        quick = 'https://docs.example.invalid/share/s/sample-1'
        workspace = 'https://workspace.example.invalid/adw/#/preview/s/sample-2?mode=read'
        raw = (f'[{quick}] {workspace} '
               'https://other.example.invalid/share/s/ '
               'https://other.example.invalid/#/preview/sample '
               'https://other.example.invalid/?next=/share/s/sample')
        self.assertEqual(web.alfresco_links(raw), [quick, workspace])

    def test_download_preserves_origin_and_uses_attachment(self):
        node = 'c4980e44-92ac-41a5-91dc-2b2183c61de8'
        api = 'https://docs.example.invalid:8443/alfresco/api/-default-/public/alfresco/versions/1'
        cases = {
            'https://docs.example.invalid:8443/share/s/token_1': api + '/shared-links/token_1/content?attachment=true',
            'https://docs.example.invalid:8443/adw/#/preview/s/token-2?ignored=1': api + '/shared-links/token-2/content?attachment=true',
            'https://docs.example.invalid:8443/share/page/site/testing/document-details?nodeRef=workspace%3A%2F%2FSpacesStore%2F' + node:
                api + '/nodes/' + node + '/content?attachment=true',
        }
        for source, target in cases.items():
            self.assertEqual(web.alfresco_download_url(source), target)
            result = web.specifications_page('token', results=[('ABC-1', [(source, '')], '')]).decode()
            self.assertIn('href="' + escape(target) + '"', result)
            self.assertIn('href="' + escape(source) + '"', result)
            self.assertIn('>Télécharger</a>', result)

    def test_no_generated_download_for_ambiguous_or_insecure_urls(self):
        for source in (
            'https://docs.example.invalid/share/s/../secret',
            'https://docs.example.invalid/share/s/token%2fsecret',
            'https://docs.example.invalid/share/?next=/share/s/token',
            'http://docs.example.invalid/share/s/token',
            'https://docs.example.invalid@other.example.invalid/share/s/token',
            'https://docs.example.invalid/share/page/document-details?nodeRef=not-a-node',
        ):
            self.assertIsNone(web.alfresco_download_url(source))
            result = web.specifications_page('token', results=[('ABC-1', [(source, '')], '')]).decode()
            self.assertNotIn('>Télécharger</a>', result)

    def test_recognizes_legacy_content_on_a_generic_portal(self):
        path = ('/docs/gateway/wcservice/api/node/content/workspace/SpacesStore/'
                '12345678-1234-4234-8234-123456789abc/')
        href = 'https://portal.example.invalid' + path + 'Spécification.doc'
        encoded = 'https://portal.example.invalid' + path + 'Sp%C3%A9cification.doc'
        self.assertEqual(web.alfresco_links(f'[Document|{href}]'), [href])
        self.assertEqual(web.alfresco_download_url(href), encoded)
        self.assertEqual(web.alfresco_download_url(encoded), encoded)
        self.assertEqual(web.alfresco_links(f'<a href="{encoded}">Spécification</a>'), [encoded])
        self.assertEqual(web.alfresco_links(href + '?example=1'), [href + '?example=1'])
        self.assertIsNone(web.alfresco_download_url(href + '?example=1'))
        for bad in (path + '%2e%2e', path + '%2Ffake.doc', path + '%252Ffake.doc',
                    path.replace('12345678', 'not-a-node') + 'fake.doc',
                    path.replace('/gateway', '/..') + 'fake.doc'):
            url = 'https://portal.example.invalid' + bad
            self.assertFalse(web.alfresco_links(url))
            self.assertIsNone(web.alfresco_download_url(url))

    def test_structured_jira_comment(self):
        url = 'https://docs-alfresco.example.invalid/s/x'
        body = {'type': 'doc', 'content': [{'type': 'paragraph', 'content': [
            {'type': 'text', 'text': 'Le document', 'marks': [
                {'type': 'link', 'attrs': {'href': url}}]},
            {'type': 'inlineCard', 'attrs': {'url': url}},
        ]}]}
        self.assertEqual(web.alfresco_links(body), [url])

    def test_paginated_comments_and_error_isolation(self):
        class Client(web.JiraClient):
            url = 'https://jira.example.invalid'
            def __init__(self):
                self.calls = []
            def get(self, path, params):
                self.calls.append((path, params['startAt']))
                if '/ABC-2/' in path:
                    raise web.SafetyError('Jira répond HTTP 403 : aucune opération.')
                if '/ABC-3/' in path:
                    return {'comments': [], 'startAt': 0, 'total': 0}
                if params['startAt'] == 0:
                    return {'comments': [{'id': '22', 'body': 'Voir aussi'}], 'startAt': 0, 'total': 2}
                return {'comments': [{'id': '23', 'body': {'type':'text','text':
                        'https://alfresco.example.invalid/spec'}}], 'startAt': 1, 'total': 2}
        c = Client()
        got = web.specification_results(c, ['ABC-1', 'ABC-2', 'ABC-3'])
        self.assertEqual(got[0], ('ABC-1', [('https://alfresco.example.invalid/spec', '23')], ''))
        self.assertIn('403', got[1][2])
        self.assertEqual(got[2], ('ABC-3', [], ''))
        self.assertEqual(len(c.calls), 4)
        self.assertTrue(all(path.endswith('/comment') for path, _ in c.calls))

    def test_http_tab_post_and_origin(self):
        seen = []
        legacy = ('https://portal.example.invalid/docs/wcservice/api/node/content/workspace/SpacesStore/'
                  '12345678-1234-4234-8234-123456789abc/Sp%C3%A9cification.doc')
        class Client:
            url = 'https://jira.example.invalid'
            def comments(self, key, *, allow_structured):
                seen.append((key, allow_structured))
                return [{'id': '12', 'body': 'https://alfresco.example.invalid/test?a=1&b=2'},
                        {'id': '13', 'body': f'[Document|{legacy}]'}]
        class Handler(web.Handler):
            pilot = web.Pilot(jira_factory=Client, outlook_factory=lambda: self.fail('Outlook touched'))
        with tempfile.TemporaryDirectory() as tmp, HTTPServer(('127.0.0.1', 0), Handler) as server:
            Handler.spec_state = Path(tmp) / '.jira_specs_state.json'
            worker = threading.Thread(target=server.serve_forever, daemon=True)
            worker.start()
            try:
                url = f'http://127.0.0.1:{server.server_port}/specifications'
                with urlopen(url, timeout=5) as res:
                    form = res.read().decode()
                self.assertIn('aria-current=page>Spécifications', form)
                self.assertFalse(seen)
                payload = urlencode({'csrf': Handler.csrf, 'tickets': '<script> & ABC-11'}).encode()
                for bad in (Request(url, data=b'tickets=ABC-11'),
                            Request(url, data=payload, headers={'Origin':'https://example.invalid'})):
                    with self.assertRaises(HTTPError) as err:
                        urlopen(bad, timeout=5)
                    self.assertEqual(err.exception.code, 403)
                self.assertFalse(seen)
                with urlopen(Request(url, data=payload), timeout=5) as res:
                    page = res.read().decode()
                self.assertEqual(seen, [('ABC-11', True)])
                self.assertIn('https://alfresco.example.invalid/test?a=1&amp;b=2', page)
                self.assertIn('focusedCommentId=12#comment-12', page)
                self.assertIn('focusedCommentId=13#comment-13', page)
                self.assertIn(f'href="{legacy}"', page)
                self.assertIn('Spécification.doc', page)
                self.assertIn('Télécharger et classer le lot', page)
                self.assertIn('&lt;script&gt; &amp; ABC-11', page)
                self.assertIn('noopener noreferrer', page)
            finally:
                server.shutdown()
                worker.join(3)


if __name__ == '__main__':
    unittest.main()
