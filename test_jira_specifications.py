import threading
import unittest
from html import escape
from http.server import HTTPServer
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
        class Client:
            url = 'https://jira.example.invalid'
            def comments(self, key, *, allow_structured):
                seen.append((key, allow_structured))
                return [{'id': '12', 'body': 'https://alfresco.example.invalid/test?a=1&b=2'}]
        class Handler(web.Handler):
            pilot = web.Pilot(jira_factory=Client, outlook_factory=lambda: self.fail('Outlook touched'))
        with HTTPServer(('127.0.0.1', 0), Handler) as server:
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
                self.assertIn('&lt;script&gt; &amp; ABC-11', page)
                self.assertIn('noopener noreferrer', page)
            finally:
                server.shutdown()
                worker.join(3)


if __name__ == '__main__':
    unittest.main()
