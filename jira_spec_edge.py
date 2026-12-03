"""Récupère le lot dans une session Edge visible, sans accéder au profil habituel."""
from __future__ import annotations

import asyncio
import hashlib
import os
import re
import shutil
import tempfile
from pathlib import Path
from urllib.parse import urlsplit

from jira_spec_export import (DOCUMENT_EXTENSIONS, ExportError, MAX_FILE,
                              legacy_filename, origin, valid_server)

FIRST_SIGN_IN_MS = 95000
FOLLOWUP_MS = 12000


class NoBrowserDownload(ExportError):
    def __init__(self, message, sign_in=False):
        super().__init__(message)
        self.sign_in = sign_in


def looks_like_sign_in(url: str, approved: str) -> bool:
    # The page may stay on an identity provider or on a sign-in path after
    # navigating to the document. Do not guess authentication from a timeout alone.
    try:
        location = urlsplit(url)
        return location.scheme == 'https' and (
            origin(url) != approved or bool(re.search(
                r'(^|/)(auth|login|logon|signin|sso|adfs|oauth2|saml|cas)(/|$)',
                location.path, re.I)))
    except ValueError:
        return False


def edge_profile(server: str) -> Path:
    appdata = os.environ.get('LOCALAPPDATA')
    if os.name != 'nt' or not appdata or not Path(appdata).is_absolute():
        raise ExportError('Le mode Edge est réservé au PC Windows.')
    suffix = hashlib.sha256(server.encode()).hexdigest()[:16]
    return Path(appdata) / 'JiraOutlook' / 'Edge-Alfresco' / suffix


def validate_url(url: str, server: str) -> None:
    parts = urlsplit(url)
    if (not valid_server(server) or parts.scheme != 'https' or parts.username is not None
            or origin(url) != server or parts.fragment):
        raise ExportError('Le navigateur ne peut pas télécharger depuis un autre serveur.')


async def enter_download(page, url, timeout, driver_error):
    # Normal top-level navigation allows the user to sign in if redirected.
    # A navigation that becomes an attachment may report ERR_ABORTED.
    async with page.expect_download(timeout=timeout) as outcome:
        try:
            await page.goto(url, wait_until='commit', timeout=min(timeout, 15000))
        except driver_error:
            pass
    return await outcome.value


def check_downloaded_file(path: Path, filename: str) -> None:
    if Path(filename).suffix.lower() not in DOCUMENT_EXTENSIONS:
        raise ExportError('Edge n’a pas reçu un type de document pris en charge.')
    if not 0 < path.stat().st_size <= MAX_FILE:
        raise ExportError('Document vide ou supérieur à 64 Mio.')
    with path.open('rb') as f:
        start = f.read(512).decode('utf-8-sig', errors='replace').lstrip().lower()
    if start.startswith(('<!doctype html', '<html', '<head', '<script', '<?xml')):
        raise ExportError('Edge a reçu une page du portail, pas un document.')


async def download_file(page, url, approved, target, first, errors):
    driver_error, timeout_error = errors
    validate_url(url, approved)
    try:
        try:
            download = await enter_download(page, url, FIRST_SIGN_IN_MS if first else FOLLOWUP_MS, driver_error)
        except timeout_error:
            if not first:
                raise
            # Some identity providers land on a home page after sign-in rather
            # than returning to the attachment. Retry that one URL once.
            download = await enter_download(page, url, FOLLOWUP_MS, driver_error)
    except timeout_error as exc:
        sign_in = looks_like_sign_in(getattr(page, 'url', ''), approved)
        detail = ('La connexion au portail semble incomplète dans Edge.'
                  if sign_in else 'Ce lien n’a pas déclenché de téléchargement dans Edge.')
        raise NoBrowserDownload(detail, sign_in) from exc
    validate_url(download.url, approved)
    try:
        source = Path(await asyncio.wait_for(download.path(), timeout=65))
    except (TimeoutError, asyncio.TimeoutError) as exc:
        await download.cancel()
        raise ExportError('Le téléchargement dans Edge a dépassé le délai autorisé.') from exc
    except driver_error as exc:
        raise ExportError('Edge a interrompu ou bloqué le téléchargement.') from exc
    filename = download.suggested_filename
    fallback = legacy_filename(urlsplit(url).path)
    if fallback and not Path(filename).suffix:
        filename = fallback
    if (fallback and Path(fallback).suffix.lower() in DOCUMENT_EXTENSIONS
            and Path(fallback).suffix.lower() != '.txt' and Path(filename).suffix.lower() == '.txt'):
        raise ExportError('Le portail a renvoyé un fichier texte au lieu du document demandé.')
    check_downloaded_file(source, filename)
    shutil.copyfile(source, target)
    await download.delete()
    return filename


async def run_edge_batch(approved, urls, on_file):
    """Télécharge et passe chaque fichier au même classeur que le mode direct."""
    profile = edge_profile(approved)
    try:
        from playwright.async_api import Error, TimeoutError as BrowserTimeout, async_playwright
    except ImportError as exc:
        raise ExportError('Lance une fois Installer_Mode_Edge.bat, puis réessaie.') from exc
    profile.mkdir(parents=True, exist_ok=True)
    try:
        with tempfile.TemporaryDirectory(prefix='jira-edge-') as downloads:
            async with async_playwright() as playwright:
                context = await playwright.chromium.launch_persistent_context(
                    str(profile), channel='msedge', headless=False, accept_downloads=True,
                    chromium_sandbox=True, downloads_path=downloads, timeout=20000)
                try:
                    page = context.pages[0] if context.pages else await context.new_page()
                    failures, first = {}, True
                    for i, url in enumerate(urls):
                        path = Path(downloads) / f'spec-classee-{i}'
                        try:
                            filename = await download_file(page, url, approved, path, first, (Error, BrowserTimeout))
                            on_file(url, path, filename)
                            first = False
                        except NoBrowserDownload as exc:
                            failures[url] = str(exc)
                            if exc.sign_in:
                                # Don't repeat the same sign-in failure for every URL.
                                break
                            first = False
                        except (ExportError, OSError) as exc:
                            first = False
                            failures[url] = str(exc) if isinstance(exc, ExportError) else 'Écriture du fichier impossible.'
                        finally:
                            path.unlink(missing_ok=True)
                finally:
                    await context.close()
                return failures
    except Error as exc:
        raise ExportError('Le mode Edge n’a pas pu démarrer ou Edge a été fermé. Vérifie si ton poste autorise ce mode.') from exc


def fetch_batch(approved, urls, on_file):
    return asyncio.run(run_edge_batch(approved, urls, on_file))
