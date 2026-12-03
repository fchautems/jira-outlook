"""Local storage for Jira specifications, independent from the Jira session."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import stat
import tempfile
import time
from email.message import Message
from pathlib import Path
from urllib.parse import unquote, urlsplit

MAX_FILE = 64 * 1024**2
MAX_BATCH = 40
DOCUMENT_EXTENSIONS = {
    '.pdf', '.doc', '.docx', '.odt', '.rtf', '.txt', '.xls', '.xlsx', '.ods', '.csv', '.ppt', '.pptx',
    '.odp', '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.md', '.zip',
}


ALFRESCO_NODE_ID = r'[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}'
LEGACY_CONTENT_PATH = re.compile(
    r'(?:/[A-Za-z0-9_-]+)*/wcservice/api/node/content/workspace/SpacesStore/'
    + ALFRESCO_NODE_ID + r'/([^/]{1,2048})', re.I)


def legacy_filename(path: str) -> str | None:
    match = LEGACY_CONTENT_PATH.fullmatch(path)
    if not match:
        return None
    try:
        filename = unquote(match.group(1), errors='strict')
    except UnicodeError:
        return None
    if filename in ('.', '..') or re.search(r'[/\\%\x00-\x1f\x7f]', filename):
        return None
    return filename


class ExportError(ValueError):
    pass


def origin(url: str) -> str:
    parts = urlsplit(url)
    return f'https://{parts.netloc.lower()}'


def names(value) -> tuple[str, ...]:
    values = value if isinstance(value, list) else [value]
    found = {}
    for item in values:
        if isinstance(item, dict):
            item = next((item[k] for k in ('name', 'value', 'label') if isinstance(item.get(k), str) and item[k].strip()), '')
        if isinstance(item, str) and item.strip():
            found.setdefault(item.strip().casefold(), item.strip())
    return tuple(found.values())


def component(value: str, fallback: str) -> str:
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f\x7f]', '_', value).strip(' .')[:115].rstrip(' .')
    device = r'(?i)^(CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]|CONIN\$|CONOUT\$)(\s*\.|$)'
    if re.match(device, value):
        value = '_' + value
    return value or fallback


def release_folder(name: str) -> str:
    if not name:
        return 'Sans release Jira'
    clean = component(name, 'Release')
    if clean != name or clean.casefold() == 'sans release jira':
        clean += ' ~' + hashlib.sha256(name.casefold().encode()).hexdigest()[:10]
    return clean



def project_folder(name: str) -> str:
    if not name:
        return 'Sans projet'
    clean = component(name, 'Projet')
    if clean != name or clean.casefold() == 'sans projet':
        clean += ' ~' + hashlib.sha256(name.casefold().encode()).hexdigest()[:10]
    return clean


def valid_grouping(value: str) -> str:
    return value if value in ('nested', 'project', 'ticket') else 'nested'


def state_payload(path: Path) -> dict:
    try:
        regular(path)
        if path.stat().st_size > 32768:
            return {}
        data = json.loads(path.read_text(encoding='utf-8'))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def load_state(path: Path) -> tuple[str, str]:
    data = state_payload(path)
    keys = data.get('tickets', [])
    if not isinstance(keys, list) or any(not isinstance(k, str) or
            not re.fullmatch(r'[A-Z][A-Z0-9_]*-[1-9][0-9]*', k) for k in keys):
        keys = []
    return '\n'.join(keys[:200]), valid_grouping(data.get('classement', ''))


def approved_server(path: Path) -> str:
    url = state_payload(path).get('serveur Alfresco', '')
    return valid_server(url)


def valid_server(url) -> str:
    if not isinstance(url, str) or not re.fullmatch(r'https://(?:[A-Za-z0-9.-]+|\[[0-9A-Fa-f:]+\])(?::[0-9]{1,5})?', url):
        return ''
    try:
        parts = urlsplit(url)
        _ = parts.port
    except ValueError:
        return ''
    return url if parts.hostname else ''


def saved_download_mode(path: Path) -> str:
    return 'edge' if state_payload(path).get('mode de téléchargement') == 'edge' else 'direct'


def save_state(path: Path, keys: list[str], grouping: str, server=None, mode=None) -> None:
    if path.exists() or path.is_symlink():
        regular(path)
    server = approved_server(path) if server is None else valid_server(server)
    settings = {'tickets': keys, 'classement': valid_grouping(grouping)}
    if server:
        settings['serveur Alfresco'] = server
        if (saved_download_mode(path) if mode is None else mode) == 'edge':
            settings['mode de téléchargement'] = 'edge'
    atomic_json(path, settings)


def atomic_json(path: Path, data: dict):
    tmp = None
    try:
        with tempfile.NamedTemporaryFile('w', dir=path.parent, encoding='utf-8', delete=False) as f:
            tmp = Path(f.name)
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    finally:
        if tmp is not None:
            tmp.unlink(missing_ok=True)

def local_dir(path: Path) -> Path:
    path.mkdir(exist_ok=True)
    regular(path, directory=True)
    return path


def regular(path: Path, directory=False) -> None:
    facts = path.lstat()
    if (facts.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT
            if hasattr(facts, 'st_file_attributes') else stat.S_ISLNK(facts.st_mode)):
        raise ExportError('Les liens et jonctions ne sont pas utilisés pour le classement.')
    if not (stat.S_ISDIR(facts.st_mode) if directory else stat.S_ISREG(facts.st_mode)):
        raise ExportError('Emplacement de classement invalide.')


def sha_file(path: Path) -> str:
    regular(path)
    checksum = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024**2), b''):
            checksum.update(chunk)
    return checksum.hexdigest()


def download(path: Path, url: str, approved: str) -> str:
    """GET only a generated HTTPS Alfresco endpoint on the user's selected origin."""
    import requests

    parts = urlsplit(url)
    legacy_name = legacy_filename(parts.path) if not parts.query else None
    api = (parts.query == 'attachment=true' and re.fullmatch(
        r'/alfresco/api/-default-/public/alfresco/versions/1/'
        r'(?:nodes|shared-links)/[A-Za-z0-9_-]{1,128}/content', parts.path))
    if (parts.scheme != 'https' or parts.username is not None or not parts.hostname or
            not (api or legacy_name) or parts.fragment or origin(url) != approved):
        raise ExportError('Adresse de téléchargement non autorisée.')
    try:
        with requests.Session() as session:
            session.trust_env = False  # Aucun jeton Jira, .netrc, proxy ni cookie navigateur.
            with session.get(url, stream=True, allow_redirects=False, verify=True, timeout=(5, 15)) as res:
                if res.status_code in (301, 302, 303, 307, 308, 401, 403):
                    raise ExportError(f'Alfresco HTTP {res.status_code} : essaie « Télécharger le lot avec Edge ».')
                if res.status_code != 200:
                    raise ExportError(f'Alfresco HTTP {res.status_code} : aucun fichier reçu.')
                meta = Message()
                meta['Content-Disposition'] = res.headers.get('Content-Disposition', '')
                filename = meta.get_filename() or legacy_name
                mime = res.headers.get('Content-Type', '').split(';', 1)[0].strip().lower()
                if mime in ('text/html', 'application/xhtml+xml', 'application/json', 'text/xml',
                            'application/xml') or mime.endswith(('+json', '+xml')):
                    raise ExportError('Alfresco a renvoyé une page ou un message, pas un document.')
                legacy_document = legacy_name and (mime == 'application/octet-stream' or mime == 'application/pdf'
                    or mime.startswith(('application/msword', 'application/vnd.', 'image/')))
                if not filename or (meta.get_content_disposition() != 'attachment' and not legacy_document):
                    raise ExportError('Alfresco n’a pas renvoyé de fichier joint. Essaie dans le navigateur.')
                size, started = 0, time.monotonic()
                with path.open('wb') as out:
                    for chunk in res.iter_content(chunk_size=64*1024):
                        size += len(chunk)
                        if size > MAX_FILE or time.monotonic() - started > 60:
                            raise ExportError('Téléchargement trop volumineux ou trop lent. Essaie dans le navigateur.')
                        out.write(chunk)
                if not size:
                    raise ExportError('Alfresco a renvoyé un fichier vide.')
                return filename
    except requests.RequestException as exc:
        raise ExportError('Alfresco inaccessible en mode automatique. Essaie dans le navigateur.') from exc


def index_for(folder: Path) -> tuple[Path, dict]:
    path = folder / 'Index des spécifications.json'
    if not path.exists() and not path.is_symlink():
        return path, {'documents': {}}
    regular(path)
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        if not isinstance(data['documents'], dict):
            raise ValueError
    except (ValueError, TypeError, KeyError) as exc:
        raise ExportError('Index illisible : rien n’a été écrasé.') from exc
    return path, data


def folder_parts(group: str | tuple[str, ...]) -> tuple[str, ...]:
    bits = (group,) if isinstance(group, str) else group
    if not 1 <= len(bits) <= 2:
        raise ExportError('Sous-dossier de classement invalide.')
    # Components have already been sanitized by project_folder or validated as Jira keys.
    if isinstance(group, tuple):
        if not all(b and b not in ('.', '..') and not re.search(r'[<>:"/\\|?*\x00-\x1f\x7f]', b) for b in bits):
            raise ExportError('Sous-dossier de classement invalide.')
        return bits
    return (component(group, 'Sans projet'),)


def ensure_group(folder: Path, bits: tuple[str, ...]) -> Path:
    for bit in bits:
        folder = local_dir(folder / bit)
    return folder


def store(root: Path, release: str, group: str | tuple[str, ...], source: Path, filename: str,
          refs: list[dict], destination_groups=()) -> tuple[str, bool]:
    """Keep one copy per release and record all tickets/comments pointing to it."""
    basename = filename.replace('\\', '/').rsplit('/', 1)[-1]
    ext = Path(basename).suffix
    if ext.lower() not in DOCUMENT_EXTENSIONS:
        raise ExportError('Format de document non pris en charge.')
    stem = component(basename[:-len(ext)], 'Spécification')
    clean = stem + ext
    folder = local_dir(local_dir(root) / release_folder(release))
    index, data = index_for(folder)
    digest = sha_file(source)
    entry = data['documents'].get(digest)
    # Revalidate an indexed file before assuming it is still present and unchanged.
    candidates = []
    if isinstance(entry, dict):
        rel = entry.get('fichier', '')
        if isinstance(rel, str):
            bits = rel.split('/')
            if len(bits) in (2, 3) and all(b and b not in ('.', '..') and not re.search(r'[<>:"\\|?*\x00-\x1f\x7f]', b) for b in bits):
                candidates.append(folder.joinpath(*bits))
    existing = None
    for path in candidates:
        try:
            current = folder
            for part in path.relative_to(folder).parts[:-1]:
                current = current / part
                regular(current, directory=True)
            if sha_file(path) == digest:
                existing = path
                break
        except (FileNotFoundError, ExportError):
            pass
    created = None
    new_references = []
    try:
        if existing is None:
            destination = ensure_group(folder, folder_parts(group))
            for i in range(1000):
                path = destination / (clean if not i else f'{stem} ({i+1}){ext}')
                try:
                    handle = path.open('xb')
                except FileExistsError:
                    if not path.is_symlink() and path.is_file() and sha_file(path) == digest:
                        existing = path
                        break
                    continue
                created = existing = path
                with handle, source.open('rb') as inp:
                    shutil.copyfileobj(inp, handle)
                break
            if existing is None:
                raise ExportError('Trop de fichiers portent ce nom.')
        rel = existing.relative_to(folder).as_posix()
        references = entry.get('sources', []) if isinstance(entry, dict) else []
        references = references if isinstance(references, list) else []
        for ref in refs:
            if ref not in references:
                references.append(ref)
        data['release Jira'] = release or None
        data['documents'][digest] = {'fichier': rel, 'sources': references}
        # Preserve the existing copy under its first location. Other folders get a local
        # text reference rather than a second copy or an executable shortcut.
        for target in sorted(set(destination_groups)):
            sub = ensure_group(folder, folder_parts(target))
            if sub == existing.parent:
                continue
            pointer = sub / f'{component(existing.name, "Spécification")[:65]} - renvoi {digest[:12]}.txt'
            try:
                handle = pointer.open('x', encoding='utf-8')
            except FileExistsError:
                continue
            new_references.append(pointer)
            with handle as f:
                f.write('Ce document est déjà classé dans cette release.\n'
                        f'Chemin depuis ce dossier : {os.path.relpath(existing, sub)}\n'
                        f'Chemin dans la release : {rel}\n')
        atomic_json(index, data)
        return f'{folder.name}/{rel}', created is not None
    except BaseException:
        for pointer in new_references:
            pointer.unlink(missing_ok=True)
        if created is not None:
            created.unlink(missing_ok=True)
        raise
