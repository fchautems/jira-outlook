import sys
import json
import tempfile
import threading
import unittest
from http.server import HTTPServer
from pathlib import Path
from types import SimpleNamespace
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from unittest.mock import MagicMock, patch

import jira_spec_export as export
import jira_web as web


class Storage(unittest.TestCase):
    def test_same_content_different_names_and_groups_keeps_all_refs(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            root = base / 'Spécifications'
            file = base / 'download'
            file.write_bytes(b'example')
            first = export.store(root, 'Release 1.4', 'P-7', file, 'spec.pdf', [{'ticket':'P-7'}])
            second = export.store(root, 'Release 1.4', 'P-8', file, 'another.pdf', [{'ticket':'P-8'}])
            self.assertEqual(first, ('Release 1.4/P-7/spec.pdf', True))
            self.assertEqual(second, (first[0], False))
            self.assertEqual(list(root.rglob('*.pdf')), [root / first[0]])
            index = root / 'Release 1.4' / 'Index des spécifications.json'
            data = json.loads(index.read_text(encoding='utf-8'))
            self.assertEqual(next(iter(data['documents'].values()))['sources'],
                             [{'ticket':'P-7'}, {'ticket':'P-8'}])

    def test_same_name_different_content_no_overwrite_and_release_scope(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            root = base / 'Spécifications'
            file = base / 'download'
            file.write_bytes(b'version1')
            prev, _ = export.store(root, 'R/2', 'X', file, '../../spec.pdf', [])
            file.write_bytes(b'version2')
            new, _ = export.store(root, 'R/2', 'X', file, 'spec.pdf', [])
            self.assertTrue(new.endswith('/spec (2).pdf'))
            self.assertEqual((root / prev).read_bytes(), b'version1')
            self.assertEqual((root / new).read_bytes(), b'version2')
            missing, _ = export.store(root, '', 'X', file, 'spec.pdf', [])
            self.assertEqual(missing, 'Sans release Jira/X/spec.pdf')
            self.assertNotEqual(export.release_folder('..'), export.release_folder('.'))
            with self.assertRaises(export.ExportError):
                export.store(root, 'R', 'X', file, 'unknown.cmd', [])

    def test_transfer_requires_exact_origin_and_refuses_redirection(self):
        url = 'https://docs.example.invalid' + web.ALFRESCO_CONTENT_API + '/shared-links/public1/content?attachment=true'
        session = MagicMock()
        requests = SimpleNamespace(Session=session, RequestException=OSError)
        with tempfile.TemporaryDirectory() as tmp, patch.dict(sys.modules, requests=requests):
            f = Path(tmp) / 'temp'
            with self.assertRaises(export.ExportError):
                export.download(f, url, 'https://other.example.invalid')
            session.assert_not_called()
            client = session.return_value.__enter__.return_value
            result = client.get.return_value.__enter__.return_value
            result.status_code = 302
            with self.assertRaisesRegex(export.ExportError, '302'):
                export.download(f, url, 'https://docs.example.invalid')
            self.assertFalse(f.exists())
            client.get.assert_called_once_with(url, stream=True, allow_redirects=False, verify=True, timeout=(5, 15))
            self.assertFalse(client.trust_env)
            result.status_code = 200
            result.headers = {'Content-Disposition': "attachment; filename*=UTF-8''Sp%C3%A9cification.pdf",
                              'Content-Type': 'application/pdf'}
            result.iter_content.return_value = [b'%PDF-fake']
            self.assertEqual(export.download(f, url, 'https://docs.example.invalid'), 'Spécification.pdf')
            self.assertEqual(f.read_bytes(), b'%PDF-fake')

    def test_legacy_transfer_can_use_document_name_from_path(self):
        portal = 'https://portal.example.invalid'
        url = portal + ('/docs/gateway/wcservice/api/node/content/workspace/SpacesStore/'
                        '12345678-1234-4234-8234-123456789abc/Sp%C3%A9cification.doc')
        session = MagicMock()
        requests = SimpleNamespace(Session=session, RequestException=OSError)
        with tempfile.TemporaryDirectory() as tmp, patch.dict(sys.modules, requests=requests):
            path = Path(tmp) / 'file'
            response = session.return_value.__enter__.return_value.get.return_value.__enter__.return_value
            response.status_code = 200
            response.headers = {'Content-Type':'application/msword'}
            response.iter_content.return_value = [b'fake Word content']
            self.assertEqual(export.download(path, url, portal), 'Spécification.doc')
            self.assertEqual(path.read_bytes(), b'fake Word content')
            path.unlink()
            response.headers = {'Content-Type':'text/html; charset=utf-8'}
            with self.assertRaisesRegex(export.ExportError, 'pas un document'):
                export.download(path, url, portal)
            self.assertFalse(path.exists())

    def test_target_release_and_project_from_ticket_field(self):
        class Client(web.JiraClient):
            def __init__(self):
                self._field_catalog = [
                    {'id':'customfield_212', 'name':'Version cible'},
                    {'id':'project', 'name':'Projet'},
                    {'id':'customfield_321', 'name':'Projet'},
                    {'id':'customfield_322', 'name':'Projet'},
                ]
            def get(self, path, params):
                self.seen = path, params
                return {'key':'P-7', 'fields':self.fields}
        client = Client()
        client.fields = {'project': {'key':'APP', 'name':'Projet Jira natif'},
                         'customfield_212': [{'value':'Mars'}, {'name':'Mars'}],
                         'customfield_321': {'value':'Projet Alpha'},
                         'fixVersions': [{'name':'Avril'}], 'versions': [{'name':'Février'}],
                         'summary':'Un titre', 'description':{'type':'doc','content':[
                             {'type':'paragraph','content':[{'type':'text','text':'Ligne 1'}]},
                             {'type':'paragraph','content':[{'type':'text','text':'Ligne 2'}]}]}}
        expected = web.SpecificationMetadata('Projet Alpha', ('Mars',), 'Un titre', 'Ligne 1\nLigne 2')
        self.assertEqual(client.specification_metadata('P-7'), expected)
        self.assertEqual(client.seen, ('/rest/api/2/issue/P-7', {
            'fields':'project,fixVersions,summary,description,customfield_321,customfield_322,customfield_212'}))
        del client.fields['customfield_212']
        self.assertEqual(client.specification_metadata('P-7').releases, ('Avril',))
        client.fields['customfield_322'] = 'Autre projet'
        self.assertEqual(client.specification_metadata('P-7').project, '')
        client._field_catalog = [{'id':'project', 'name':'Projet'}]
        self.assertEqual(client.specification_metadata('P-7').project, 'Projet Jira natif')
        del client.fields['fixVersions']
        self.assertEqual(client.specification_metadata('P-7').releases, ())

    def test_saved_specification_state_has_no_links_or_tokens(self):
        with tempfile.TemporaryDirectory() as directory:
            p = Path(directory) / '.jira_specs_state.json'
            self.assertEqual(export.load_state(p), ('', 'nested'))
            export.save_state(p, ['T-1', 'T-2'], 'project')
            self.assertEqual(export.load_state(p), ('T-1\nT-2', 'project'))
            export.save_state(p, ['T-3'], 'ticket')
            self.assertEqual(json.loads(p.read_text(encoding='utf-8')),
                             {'tickets':['T-3'], 'classement':'ticket'})
            p.write_text('invalid', encoding='utf-8')
            self.assertEqual(export.load_state(p), ('', 'nested'))

    def test_local_http_search_batch_and_manual_upload(self):
        class Client:
            url = 'https://jira.example.invalid'
            def comments(self, key, *, allow_structured):
                if key == 'P-1':
                    return [{'id':'12','body':'https://docs.example.invalid/share/s/abc'}]
                return [{'id':'13','body':'https://docs.example.invalid/adw/#/preview/s/abc'},
                        {'id':'14','body':'https://alfresco.example.invalid/unsupported'}]
            def specification_metadata(self, key):
                return web.SpecificationMetadata('Projet Alpha', ('Release Mars',),
                                                 'Titre ' + key, 'Description <privée>')
        class Handler(web.Handler):
            pilot = web.Pilot(jira_factory=Client, outlook_factory=lambda: self.fail('Outlook touched'))

        with tempfile.TemporaryDirectory() as tmp, HTTPServer(('127.0.0.1', 0), Handler) as server:
            Handler.spec_root = Path(tmp) / 'Spécifications'
            Handler.spec_state = Path(tmp) / '.jira_specs_state.json'
            worker = threading.Thread(target=server.serve_forever, daemon=True)
            worker.start()
            base = f'http://127.0.0.1:{server.server_port}'
            def post(path, fields):
                with urlopen(Request(base + path, data=urlencode(fields).encode()), timeout=5) as response:
                    return response.read().decode()
            def fake_download(file, url, site):
                file.write_bytes(b'PDF example')
                return 'spec.pdf'
            try:
                html = post('/specifications', {'csrf': Handler.csrf, 'tickets':'P-1 P-2', 'grouping':'nested'})
                self.assertIn('Release Mars', html)
                self.assertIn('<th scope="col">Titre</th><th scope="col">Description</th>', html)
                self.assertIn('class="shell spec-shell"', html)
                self.assertIn('type="hidden" name="origin" value="https://docs.example.invalid"', html)
                self.assertNotIn('>Rechercher et télécharger sans navigateur</button>', html)
                self.assertIn('Titre P-1', html)
                self.assertIn('Description &lt;privée&gt;', html)
                self.assertIn('Télécharger et classer le lot', html)
                params = {'csrf': Handler.csrf, 'nonce':Handler.spec_run.nonce, 'origin':'https://docs.example.invalid'}
                with patch('jira_spec_export.download', side_effect=fake_download) as dl:
                    with self.assertRaises(HTTPError):
                        post('/spec-batch', dict(params, origin='https://other.example.invalid'))
                    dl.assert_not_called()
                    html = post('/spec-batch', params)
                    dl.assert_called_once()
                self.assertIn('Enregistré : Release Mars/Projet Alpha/P-1/spec.pdf', html)
                self.assertIn('Lot : 1 fichier(s) classé(s) ou déjà présent(s) sur 1.', html)
                self.assertIn('>Rechercher et télécharger sans navigateur</button>', html)

                # A plain search never downloads. The combined action uses only the
                # exact server approved during the preceding batch.
                search = {'csrf':Handler.csrf, 'tickets':'P-1 P-2', 'grouping':'nested'}
                with patch('jira_spec_export.download', side_effect=fake_download) as dl:
                    post('/specifications', search)
                    invalid = post('/specifications', dict(search, download_server='https://another.example.invalid'))
                    self.assertIn('Aucun fichier compatible sur le serveur mémorisé', invalid)
                    dl.assert_not_called()
                    combined = post('/specifications', dict(search, download_server='https://docs.example.invalid'))
                    dl.assert_called_once()
                    self.assertIn('Déjà présent, références mises à jour', combined)
                def fake_edge(site, urls, keep):
                    self.assertEqual(site, 'https://docs.example.invalid')
                    self.assertEqual(len(urls), 1)
                    with tempfile.TemporaryDirectory() as temporary:
                        path = Path(temporary) / 'file'
                        path.write_bytes(b'PDF example')
                        keep(urls[0], path, 'spec.pdf')
                    return {}

                one_failure = {'tries': 0}
                def failing_once(site, urls, keep):
                    one_failure['tries'] += 1
                    if one_failure['tries'] == 1:
                        return {urls[0]: 'Exemple en échec'}
                    return fake_edge(site, urls, keep)

                with patch('jira_spec_edge.fetch_batch', side_effect=failing_once):
                    failure_page = post('/spec-batch', dict(params, nonce=Handler.spec_run.nonce, mode='edge'))
                    self.assertIn('1 en échec, 0 non tenté(s).', failure_page)
                    self.assertIn('Réessayer seulement les fichiers non classés', failure_page)
                    retry_page = post('/spec-batch', {'csrf':Handler.csrf, 'nonce':Handler.spec_run.nonce, 'retry':'1'})
                    self.assertIn('0 nouveau(x), 1 déjà présent(s), 0 en échec', retry_page)
                    self.assertNotIn('Réessayer seulement les fichiers non classés', retry_page)
                    self.assertEqual(one_failure['tries'], 2)

                with patch('jira_spec_edge.fetch_batch', side_effect=fake_edge) as edge, \
                        patch('jira_spec_export.download') as direct:
                    edge_page = post('/spec-batch', dict(params, nonce=Handler.spec_run.nonce, mode='edge'))
                    self.assertIn('Rechercher et télécharger avec Edge', edge_page)
                    self.assertIn('Lot : 1 fichier(s) classé(s) ou déjà présent(s) sur 1.', edge_page)
                    post('/specifications', dict(search, download_server='https://docs.example.invalid'))
                    self.assertEqual(edge.call_count, 2)
                    direct.assert_not_called()

                folder = Handler.spec_root / 'Release Mars'
                self.assertEqual(list(folder.rglob('*.pdf')), [folder / 'Projet Alpha/P-1/spec.pdf'])
                pointers = list((folder / 'Projet Alpha/P-2').glob('*renvoi*.txt'))
                self.assertEqual(len(pointers), 1)
                self.assertIn('Projet Alpha/P-1/spec.pdf', pointers[0].read_text(encoding='utf-8'))

                boundary = b'--TEST_SPECS'
                body = []
                for name, val in (('csrf', Handler.csrf), ('nonce',Handler.spec_run.nonce), ('index','2')):
                    body.extend([boundary, f'Content-Disposition: form-data; name="{name}"'.encode(), b'', val.encode()])
                binary = b'PK\x03\x04\x80\x00\x0a\x0d\xff'
                body.extend([boundary, 'Content-Disposition: form-data; name="document"; filename="observé.docx"'.encode(),
                             b'Content-Type: application/octet-stream', b'', binary, boundary + b'--', b''])
                request = Request(base + '/spec-import', data=b'\r\n'.join(body), headers={
                    'Content-Type': 'multipart/form-data; boundary=TEST_SPECS'})
                with urlopen(request, timeout=5) as response:
                    result = response.read().decode()
                self.assertIn('P-2/observé.docx', result)
                self.assertEqual((folder / 'Projet Alpha/P-2/observé.docx').read_bytes(), binary)
                info = json.loads((folder / 'Index des spécifications.json').read_text(encoding='utf-8'))
                pdf = next(d for d in info['documents'].values() if d['fichier'].endswith('.pdf'))
                self.assertEqual({r['ticket'] for r in pdf['sources']}, {'P-1','P-2'})
                Handler.spec_run = None  # Simulate a new app session on the same disk.
                with urlopen(base + '/specifications', timeout=5) as response:
                    fresh = response.read().decode()
                self.assertIn('>P-1\nP-2</textarea>', fresh)
                self.assertIn('value="nested" selected', fresh)
                self.assertIn('Serveur mémorisé : docs.example.invalid', fresh)
                self.assertNotIn('Description &lt;privée&gt;', fresh)
            finally:
                server.shutdown()
                worker.join(3)


if __name__ == '__main__':
    unittest.main()
