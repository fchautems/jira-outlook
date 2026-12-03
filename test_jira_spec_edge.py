import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

import jira_spec_edge as edge

SERVER = 'https://docs.example.invalid'
URL = SERVER + '/wcservice/api/node/content/workspace/SpacesStore/12345678-1234-4234-8234-123456789abc/Spec.doc'


class FakeDriverError(Exception):
    pass


class FakeBrowserTimeout(FakeDriverError):
    pass


ERRORS = (FakeDriverError, FakeBrowserTimeout)


class EdgeTests(unittest.IsolatedAsyncioTestCase):
    async def test_retries_first_url_after_login_and_saves_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            src, dest = Path(tmp) / 'download', Path(tmp) / 'classification'
            src.write_bytes(b'\xd0\xcf\x11\xe0 fake Office document')
            download = SimpleNamespace(url=URL, suggested_filename='Spec.doc', path=AsyncMock(return_value=src),
                                       delete=AsyncMock())
            with patch('jira_spec_edge.enter_download', side_effect=[FakeBrowserTimeout(), download]) as go:
                filename = await edge.download_file(None, URL, SERVER, dest, True, ERRORS)
            self.assertEqual(filename, 'Spec.doc')
            self.assertEqual(dest.read_bytes(), src.read_bytes())
            self.assertEqual([call.args[2] for call in go.await_args_list], [edge.FIRST_SIGN_IN_MS, edge.FOLLOWUP_MS])
            download.delete.assert_awaited_once()

    async def test_rejects_unapproved_origin_before_navigation_or_import(self):
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / 'data'
            other = 'https://other.example.invalid/file.doc'
            with patch('jira_spec_edge.enter_download') as go:
                with self.assertRaises(edge.ExportError):
                    await edge.download_file(None, other, SERVER, dest, True, ERRORS)
                go.assert_not_called()
            with patch('jira_spec_edge.enter_download', return_value=SimpleNamespace(url=other, path=AsyncMock())):
                with self.assertRaises(edge.ExportError):
                    await edge.download_file(None, URL, SERVER, dest, True, ERRORS)
            self.assertFalse(dest.exists())

    async def test_distinguishes_an_auth_page_from_a_link_that_is_not_an_attachment(self):
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / 'classification'
            with patch('jira_spec_edge.enter_download', side_effect=FakeBrowserTimeout):
                for current, auth in [(SERVER + '/overview', False), (SERVER + '/sso/login', True),
                                      ('https://identity.example.invalid/auth', True)]:
                    with self.assertRaises(edge.NoBrowserDownload) as failure:
                        await edge.download_file(SimpleNamespace(url=current), URL, SERVER, dest, False, ERRORS)
                    self.assertEqual(failure.exception.sign_in, auth)

    async def test_rejects_text_in_place_of_expected_word_document(self):
        with tempfile.TemporaryDirectory() as tmp:
            src, dest = Path(tmp) / 'download', Path(tmp) / 'classification'
            src.write_text('Access denied.', encoding='utf-8')
            download = SimpleNamespace(url=URL, suggested_filename='Error.txt', path=AsyncMock(return_value=src))
            with patch('jira_spec_edge.enter_download', return_value=download):
                with self.assertRaisesRegex(edge.ExportError, 'au lieu du document'):
                    await edge.download_file(None, URL, SERVER, dest, False, ERRORS)
            self.assertFalse(dest.exists())

    async def test_rejects_login_pages_even_if_named_like_a_document(self):
        with tempfile.TemporaryDirectory() as tmp:
            src, dest = Path(tmp) / 'download', Path(tmp) / 'classification'
            src.write_bytes(b'<!DOCTYPE html><html><head><title>Sign in</title></head></html>')
            download = SimpleNamespace(url=URL, suggested_filename='Spec.doc', path=AsyncMock(return_value=src))
            with patch('jira_spec_edge.enter_download', return_value=download):
                with self.assertRaisesRegex(edge.ExportError, 'pas un document'):
                    await edge.download_file(None, URL, SERVER, dest, True, ERRORS)
            self.assertFalse(dest.exists())


if __name__ == '__main__':
    unittest.main()
