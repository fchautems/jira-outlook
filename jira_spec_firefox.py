"""Protocol for classifying files downloaded by the user's Firefox profile."""
from __future__ import annotations

import os
import secrets
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import urlsplit

from jira_spec_edge import check_downloaded_file
from jira_spec_export import (DOCUMENT_EXTENSIONS, ExportError, component,
                              legacy_filename, origin, regular, valid_server)


def browser_filename(url: str) -> str | None:
    parts = urlsplit(url)
    name = legacy_filename(parts.path)
    if parts.scheme != 'https' or parts.username is not None or parts.query or parts.fragment or not name:
        return None
    suffix = Path(name).suffix
    if suffix.lower() not in DOCUMENT_EXTENSIONS:
        return None
    return component(name[:-len(suffix)], 'Document')[:75] + suffix


@dataclass
class BrowserBatch:
    approved: str
    # canonical download -> original Jira link
    urls: dict[str, str]
    token: str = field(default_factory=lambda: secrets.token_hex(20))
    received: set[int] = field(default_factory=set)
    classified: int = 0
    failed: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def jobs(self):
        for index, url in enumerate(self.urls):
            name = browser_filename(url)
            if name is None or origin(url) != self.approved or valid_server(self.approved) != self.approved:
                raise ExportError('Adresse ou type de document non pris en charge dans Firefox.')
            relative = f'JiraOutlook-{self.token}/{index}/{name}'
            yield {'index': index, 'url': url, 'filename': relative}

    def staged_file(self, index: int, candidate: str, mime: str, final_url: str):
        if not 0 <= index < len(self.urls) or index in self.received:
            raise ExportError('Document non reconnu ou déjà traité.')
        job = list(self.jobs())[index]
        final = urlsplit(final_url)
        if final.scheme != 'https' or final.username is not None or origin(final_url) != self.approved:
            raise ExportError('Firefox a été redirigé hors du serveur choisi.')
        path = Path(candidate)
        expected = Path(job['filename'])
        if (not path.is_absolute() or '..' in path.parts or
                tuple(map(os.path.normcase, path.parts[-3:])) != tuple(map(os.path.normcase, expected.parts))):
            raise ExportError('Le fichier ne correspond pas au dossier temporaire prévu pour ce lot.')
        for folder in (path.parent.parent, path.parent):
            regular(folder, directory=True)
        regular(path)
        mime = mime.lower().partition(';')[0].strip()
        if mime in ('text/html', 'application/xhtml+xml', 'application/json', 'text/xml', 'application/xml') or (
                mime == 'text/plain' and expected.suffix.lower() not in ('.txt', '.csv', '.md')):
            raise ExportError('Firefox a reçu une page du portail, pas le fichier attendu.')
        check_downloaded_file(path, expected.name)
        return path, expected.name
