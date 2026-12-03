"""Interface locale Jira/Outlook : un ticket ou lots contrôlés."""
from __future__ import annotations

import hashlib
import html
import json
import logging
import os
import re
import secrets
import sys
import subprocess
import tempfile
import time
import webbrowser
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, replace
from datetime import datetime
from email.parser import BytesParser
from email.policy import default as email_policy
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlsplit, urlunsplit

from jira_outlook_v8 import (Config, Executor, Mail, OutlookAccess, SafetyError,
                             latest, mail_keys, norm, ticket_of, metadata_check)

import jira_spec_export as spec_export
import jira_spec_edge as spec_edge
import jira_spec_firefox as spec_firefox

BASE = Path(__file__).resolve().parent
KEY = re.compile(r'[A-Z][A-Z0-9_]*-[1-9][0-9]*', re.I)
CLOSED = {'fermee', 'ferme', 'closed'}


def read_env(path: Path, require_token: bool = True) -> tuple[str, str]:
    try:
        lines = path.read_text(encoding='utf-8-sig').splitlines()
    except (OSError, UnicodeError) as exc:
        raise SafetyError('Fichier jira_api.env introuvable ou illisible dans ce dossier.') from exc
    values = {}
    for raw in lines:
        line = raw.strip()
        if not line or line.startswith('#') or '=' not in line:
            continue
        name, value = line.split('=', 1)
        value = value.strip()
        if len(value) >= 2 and value[0] in "\"'" and value[-1] == value[0]:
            value = value[1:-1]
        values[name.strip()] = value
    url, token = values.get('JIRA_BASE_URL', '').strip().rstrip('/'), values.get('JIRA_TOKEN', '').strip()
    try:
        parts = urlsplit(url)
        valid = parts.scheme == 'https' and bool(parts.hostname) and parts.username is None and parts.password is None and not parts.query and not parts.fragment
    except ValueError:
        valid = False
    if not valid:
        raise SafetyError('Adresse Jira HTTPS non configurée : vérifier jira_api.env.')
    if require_token and not token:
        raise SafetyError('Clé API Jira non configurée : ouvre Paramètres pour l’ajouter.')
    return url, token


def read_mention_name(path: Path) -> str:
    try:
        for line in path.read_text(encoding='utf-8-sig').splitlines():
            if '=' in line:
                key, value = line.split('=', 1)
                if key.strip() == 'JIRA_MENTION_NAME':
                    return value.strip().strip('"\'')
    except OSError:
        pass
    return ''


def save_settings(path: Path, name: str, new_token: str) -> None:
    if len(name) > 100 or any(ord(c) < 32 for c in name) or '\n' in new_token or '\r' in new_token:
        raise SafetyError('Nom @ ou clé API invalide.')
    _, old_token = read_env(path, require_token=False)
    token = new_token.strip() or old_token
    existing = path.read_text(encoding='utf-8-sig').splitlines()
    lines = [line for line in existing if line.split('=', 1)[0].strip() not in ('JIRA_TOKEN', 'JIRA_MENTION_NAME')]
    lines.extend((f'JIRA_TOKEN={token}', f'JIRA_MENTION_NAME={name.strip()}'))
    temp = path.with_name(path.name + '.tmp')
    try:
        temp.write_text('\n'.join(lines) + '\n', encoding='utf-8')
        read_env(temp, require_token=False)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def jira_session(token: str):
    # Le POC active le magasin de certificats Windows avant requests.
    import truststore
    truststore.inject_into_ssl()
    import requests
    class BearerAuth(requests.auth.AuthBase):
        def __call__(self, request):
            request.headers['Authorization'] = f'Bearer {token}'
            return request
    session = requests.Session()
    session.auth = BearerAuth()
    return session


def safe_key(value: str) -> str:
    key = value.strip().upper()
    if not KEY.fullmatch(key) or len(key) > 64:
        raise SafetyError('Indique un seul numéro Jira, par exemple ABC-123.')
    return key


def identity(user: dict) -> tuple[str, str] | None:
    if not isinstance(user, dict):
        return None
    for field in ('accountId', 'key', 'name'):
        value = user.get(field)
        if isinstance(value, str) and value.strip():
            return field, value.strip().casefold()
    return None


def same_user(assignee: object, me: dict) -> bool:
    if not isinstance(assignee, dict):
        return False
    # N'utiliser que des identifiants présents des deux côtés ; le nom d'affichage
    # peut être partagé par plusieurs personnes ou changer.
    for field in ('accountId', 'key', 'name'):
        if isinstance(assignee.get(field), str) and isinstance(me.get(field), str):
            return assignee[field].casefold() == me[field].casefold()
    return False


def mention_in_body(body: object, me: dict, alias: str = '') -> bool:
    if not isinstance(body, str):
        raise SafetyError('Format du commentaire Jira inconnu : aucun déplacement.')
    # Jira Server/DC et Cloud peuvent rendre une mention comme identifiant.
    for key in ('accountId', 'key', 'name'):
        ident = me.get(key)
        if not isinstance(ident, str) or not ident:
            continue
        for marker in (f'[~accountid:{ident}]', f'[~{ident}]'):
            if marker.casefold() in body.casefold():
                return True
    for display in (me.get('displayName'), alias):
        if not isinstance(display, str) or not display.strip():
            continue
        normalized = norm(body)
        name = norm(display)
        if re.search(r'(?<!\w)@\s*' + re.escape(name) + r'(?![\w-])', normalized):
            return True
    return False


def jira_timestamp(value: object) -> datetime | None:
    if not isinstance(value, str):
        return None
    try:
        stamp = datetime.fromisoformat(value.replace('Z', '+00:00'))
        return stamp if stamp.tzinfo is not None else None
    except ValueError:
        return None


@dataclass(frozen=True)
class JiraFacts:
    key: str
    status: str
    assignee: bool
    mentioned: bool | None
    fingerprint: str
    title: str = ''
    versions: tuple[str, ...] = ()
    version_known: bool = False
    mention_time: datetime | None = None
    components: tuple[str, ...] = ()

    @property
    def closed(self) -> bool:
        return norm(self.status) in CLOSED

@dataclass(frozen=True)
class SpecificationMetadata:
    project: str = ''
    releases: tuple[str, ...] = ()
    title: str = ''
    description: str = ''
    unavailable: bool = False


def specification_description(value) -> str:
    if isinstance(value, str):
        return value
    # Jira peut fournir du texte brut ou le format structuré Atlassian.
    parts = []
    stack = [value]
    breaks = {'paragraph', 'heading', 'listItem', 'tableRow', 'hardBreak'}
    while stack:
        node = stack.pop()
        if isinstance(node, str):
            parts.append(node)
        elif isinstance(node, dict):
            if node.get('type') in breaks:
                stack.append('\n')
            if isinstance(node.get('content'), list):
                stack.extend(child for child in reversed(node['content']) if isinstance(child, dict))
            if isinstance(node.get('text'), str):
                parts.append(node['text'])
    return ''.join(parts).strip()


class JiraClient:
    def __init__(self, env_path: Path = BASE / 'jira_api.env'):
        self.env_path = env_path
        self.url, token = read_env(env_path)
        self.mention_name = read_mention_name(env_path)
        self.session = jira_session(token)
        self._me = None

    def get(self, path: str, params=None) -> dict:
        try:
            response = self.session.get(self.url + path, params=params, headers={'Accept': 'application/json'},
                                        timeout=(15, 30), allow_redirects=False, verify=True)
            if response.status_code != 200:
                raise SafetyError(f'Jira répond HTTP {response.status_code} : aucune opération.')
            data = response.json()
            if not isinstance(data, dict):
                raise ValueError('Réponse non structurée')
            return data
        except SafetyError:
            raise
        except Exception as exc:
            raise SafetyError('Lecture Jira impossible (réseau, certificat ou réponse) : aucune opération.') from exc

    def comments(self, key: str, allow_structured: bool = False) -> list[dict]:
        out, start, total = [], 0, None
        while total is None or start < total:
            page = self.get(f'/rest/api/2/issue/{quote(key)}/comment', {'startAt': start, 'maxResults': 100})
            rows, page_start, page_total = page.get('comments'), page.get('startAt'), page.get('total')
            if not isinstance(rows, list) or not isinstance(page_start, int) or not isinstance(page_total, int) or page_start != start or page_total < 0:
                raise SafetyError('Pagination des commentaires Jira incomplète : aucun déplacement.')
            if not rows and start < page_total:
                raise SafetyError('Page vide dans les commentaires Jira : aucun déplacement.')
            if any(not isinstance(c, dict) or not isinstance(c.get('body'), (str, dict) if allow_structured else str) for c in rows):
                raise SafetyError('Commentaire Jira illisible : aucun déplacement.')
            out.extend(rows)
            start += len(rows)
            total = page_total
            if start > total or len(out) > 10000:
                raise SafetyError('Pagination des commentaires Jira incohérente.')
        return out

    def field_catalog(self) -> list[dict]:
        if not hasattr(self, '_field_catalog'):
            try:
                response = self.session.get(self.url + '/rest/api/2/field',
                                            headers={'Accept': 'application/json'}, timeout=(15, 30),
                                            allow_redirects=False, verify=True)
                fields = response.json() if response.status_code == 200 else []
                self._field_catalog = [f for f in fields if isinstance(f, dict)] if isinstance(fields, list) else []
            except Exception:
                self._field_catalog = []
        return self._field_catalog

    def target_field(self) -> str | None:
        names = {'version cible', 'versions cibles', 'version ciblee', 'versions ciblees'}
        matches = [f['id'] for f in self.field_catalog() if isinstance(f.get('id'), str)
                   and norm(f.get('name')).replace('(s)', 's') in names]
        return matches[0] if len(matches) == 1 else None

    def specification_project_fields(self) -> tuple[str, ...]:
        fields = {}
        for field in self.field_catalog():
            ident, name = field.get('id'), norm(field.get('name'))
            if isinstance(ident, str) and re.fullmatch(r'customfield_[0-9]+', ident) and name in ('projet', 'project'):
                fields.setdefault(name, []).append(ident)
        return tuple(dict.fromkeys(fields.get('projet') or fields.get('project') or ()))

    def specification_metadata(self, key: str) -> SpecificationMetadata:
        target = self.target_field()
        project_fields = self.specification_project_fields()
        requested = ['project', 'fixVersions', 'summary', 'description', *project_fields] + ([target] if target else [])
        issue = self.get(f'/rest/api/2/issue/{quote(key)}', {'fields': ','.join(dict.fromkeys(requested))})
        if str(issue.get('key', '')).upper() != key or not isinstance(issue.get('fields'), dict):
            raise SafetyError('Métadonnées de release Jira indisponibles.')
        fields = issue['fields']
        custom = [name for fid in project_fields for name in spec_export.names(fields.get(fid))]
        projects = spec_export.names(custom) if project_fields else spec_export.names(fields.get('project'))
        project = projects[0] if len(projects) == 1 else ''
        releases = spec_export.names(fields.get(target)) or spec_export.names(fields.get('fixVersions'))
        title = fields.get('summary')
        return SpecificationMetadata(project, releases, title if isinstance(title, str) else '',
                                     specification_description(fields.get('description')))

    def facts(self, key: str, full: bool = False) -> JiraFacts:
        if self._me is None:
            self._me = self.get('/rest/api/2/myself')
        me = self._me
        if identity(me) is None or not isinstance(me.get('displayName'), str):
            raise SafetyError('Identité Jira indéterminée : aucune opération.')
        target = self.target_field() if full else None
        fields_param = 'status,assignee,summary,components' + (',' + target if target else '')
        issue = self.get(f'/rest/api/2/issue/{quote(key)}', {'fields': fields_param})
        if str(issue.get('key', '')).upper() != key:
            raise SafetyError('Le numéro retourné par Jira ne correspond pas au numéro demandé.')
        fields = issue.get('fields')
        if not isinstance(fields, dict) or not isinstance(fields.get('status'), dict) or not isinstance(fields['status'].get('name'), str):
            raise SafetyError('Statut Jira manquant : aucune opération.')
        status = fields['status']['name'].strip()
        if not status:
            raise SafetyError('Statut Jira vide : aucune opération.')
        assignee = fields.get('assignee')
        if assignee is not None and not isinstance(assignee, dict):
            raise SafetyError('Assignation Jira indéterminée : aucune opération.')
        if isinstance(assignee, dict) and identity(assignee) is None:
            raise SafetyError('Identifiant de la personne assignée absent.')
        assigned = same_user(assignee, me)
        # Les commentaires ne sont nécessaires que si le ticket est ouvert et
        # n'est pas assigné à l'utilisateur. Un refus de cet endpoint n'empêche
        # pas le traitement d'un ticket déjà fermé ou assigné.
        read_comments = full or (norm(status) not in CLOSED and not assigned)
        comment_unavailable = False
        try:
            comments = self.comments(key) if read_comments else []
        except SafetyError:
            if norm(status) not in CLOSED and not assigned:
                raise
            comments, comment_unavailable = [], True
        mentions = [c for c in comments if mention_in_body(c['body'], me, getattr(self, 'mention_name', ''))]
        mentioned = bool(mentions) if read_comments and not comment_unavailable else None
        mention_dates = [jira_timestamp(c.get('updated') or c.get('created')) for c in mentions]
        mention_time = max(mention_dates) if mention_dates and all(mention_dates) else None
        title = fields.get('summary') if isinstance(fields.get('summary'), str) else ''
        raw_components = fields.get('components')
        components = (tuple(c['name'] for c in raw_components if isinstance(c, dict) and isinstance(c.get('name'), str))
                      if isinstance(raw_components, list) else ())
        raw_versions = fields.get(target) if target else None
        if raw_versions is None:
            versions = ()
        else:
            values = raw_versions if isinstance(raw_versions, list) else [raw_versions]
            versions = tuple(next((v.get(k) for k in ('name', 'value') if isinstance(v.get(k), str)), '')
                             if isinstance(v, dict) else v if isinstance(v, str) else '' for v in values)
            versions = tuple(v for v in versions if v)
        signature = (key, status, identity(assignee), identity(me), getattr(self, 'mention_name', ''), title, versions, components, target is not None, comment_unavailable,
                     [(c.get('id'), c.get('created'), c.get('updated'), c['body']) for c in comments])
        fingerprint = hashlib.sha256(json.dumps(signature, ensure_ascii=False, sort_keys=True).encode()).hexdigest()
        return JiraFacts(key, status, assigned, mentioned, fingerprint, title, versions, target is not None, mention_time, components)

    def facts_many(self, keys: list[str], full: bool = False) -> tuple[dict[str, JiraFacts], dict[str, str]]:
        """Jira en lecture seule, quatre sessions indépendantes au maximum."""
        if not keys:
            return {}, {}
        if self._me is None:
            self._me = self.get('/rest/api/2/myself')
        target = self.target_field() if full else None
        workers = min(4, len(keys))
        # Initialiser les sessions et truststore dans le fil principal ; chaque
        # session n'est ensuite utilisée que par son propre fil de travail.
        clients = [JiraClient(self.env_path) for _ in range(workers)]
        for client in clients:
            client._me = self._me
            client.mention_name = getattr(self, 'mention_name', '')
            if full:
                client._target_field = target
        chunks = [keys[index::workers] for index in range(workers)]
        def work(client, chunk):
            rows = []
            for key in chunk:
                try:
                    rows.append((key, client.facts(key, full=full), None))
                except SafetyError as exc:
                    rows.append((key, None, str(exc)))
                except Exception:
                    rows.append((key, None, 'Lecture Jira impossible ; ticket ignoré.'))
            return rows
        facts, errors = {}, {}
        with ThreadPoolExecutor(max_workers=workers) as pool:
            pending = [pool.submit(work, client, chunk) for client, chunk in zip(clients, chunks)]
            for future in as_completed(pending):
                for key, value, error in future.result():
                    if error is None:
                        facts[key] = value
                    else:
                        errors[key] = error
        return facts, errors


class WebOutlookAccess(OutlookAccess):
    """Résolution Outlook sans question bloquante dans la fenêtre de commande."""
    def scan_ticket(self, key: str) -> tuple[list[Mail], list[Mail]]:
        # Requête limitée à l'objet, puis contrôle du numéro exact par propose().
        key = safe_key(key)
        query = f'@SQL=("urn:schemas:httpmail:subject" LIKE \'%{key}%\')'
        return self.scan(self.jira, query), self.scan(self.action, query)

    def resolve_jira(self, path):
        cfg = self.cfg
        if cfg.entry_id and cfg.store_id:
            try:
                folder = self.ns.GetFolderFromID(cfg.entry_id, cfg.store_id)
                if norm(folder.Name) == norm(cfg.jira_name) and (not cfg.folder_path or str(folder.FolderPath) == cfg.folder_path):
                    return folder
            except Exception:
                pass
        found, visited = [], set()
        def visit(folder):
            uid = str(folder.StoreID), str(folder.EntryID)
            if uid in visited:
                return
            visited.add(uid)
            if norm(folder.Name) == norm(cfg.jira_name):
                found.append(folder)
            for child in self.children(folder):
                visit(child)
        try:
            for index in range(1, self.ns.Folders.Count + 1):
                visit(self.ns.Folders.Item(index))
        except Exception as exc:
            raise SafetyError('Recherche des dossiers Outlook incomplète.') from exc
        if cfg.folder_path:
            exact = [f for f in found if str(f.FolderPath) == cfg.folder_path]
            if len(exact) == 1:
                found = exact
        if len(found) != 1:
            raise SafetyError('Dossier Jira absent ou ambigu. Vérifie le fichier de configuration Outlook choisi.')
        folder = found[0]
        cfg.entry_id, cfg.store_id, cfg.folder_path = str(folder.EntryID), str(folder.StoreID), str(folder.FolderPath)
        cfg.save(path)
        return folder


@dataclass(frozen=True)
class Proposed:
    facts: JiraFacts
    operation: str
    mails: tuple[Mail, ...]
    all_jira: tuple[Mail, ...]
    all_action: tuple[Mail, ...]
    note: str
    elapsed: float = 0.0
    outlook_elapsed: float = 0.0
    jira_elapsed: float = 0.0

    @property
    def signature(self):
        return (self.facts, self.operation,
                tuple((m.uid, m.folder_id, m.subject, m.received, m.unread) for m in self.mails),
                tuple((m.uid, m.folder_id, m.subject, m.received, m.unread) for m in self.all_jira + self.all_action))


def active_mention(facts: JiraFacts, jira: tuple[Mail, ...] | list[Mail]) -> bool:
    """Un mail lu dans Jira après la mention signale qu'elle a déjà été traitée."""
    if not facts.mentioned:
        return False
    read_dates = [m.received for m in jira if not m.unread]
    if not read_dates:
        return True
    # Sans date de commentaire fiable, privilégier l'absence de déplacement.
    return facts.mention_time is not None and facts.mention_time > max(read_dates)


def currently_relevant(facts: JiraFacts, jira: tuple[Mail, ...] | list[Mail]) -> bool:
    return facts.assignee or active_mention(facts, jira)


def action_handled(action: tuple[Mail, ...] | list[Mail]) -> bool:
    return bool(action) and all(not m.unread for m in action)


def propose(key: str, facts: JiraFacts, jira: list[Mail], action: list[Mail]) -> Proposed:
    def select(records):
        for m in records:
            if m.ticket is None and key in mail_keys(m):
                raise SafetyError('Objet Outlook ambigu pour ce ticket : aucun traitement.')
        return tuple(sorted((m for m in records if m.ticket == key), key=lambda m: m.uid))
    j, a = select(jira), select(action)
    if facts.closed:
        unread = tuple(m for m in j + a if m.unread)
        return Proposed(facts, 'read' if unread else 'none', unread, j, a,
                        'Tous les mails non lus de ce ticket dans Jira et A traiter seront marqués lus.' if unread else 'Aucun mail non lu pour ce ticket.')
    # Une notification lue dans À traiter ne donne jamais l'autorisation de
    # marquer automatiquement les anciens mails d'un ticket encore ouvert.
    if a:
        return Proposed(facts, 'none', (), j, a,
                        'Notification lue dans À traiter : ticket traité, aucun déplacement.'
                        if action_handled(a) else 'Ticket présent dans À traiter : aucun marquage automatique.')
    if not currently_relevant(facts, j):
        reason = ('Mention @ antérieure à un mail Jira déjà lu : aucun nouveau déplacement.'
                  if facts.mentioned else 'Ni assigné actuellement, ni mention @ confirmée dans un commentaire Jira.')
        return Proposed(facts, 'none', (), j, a, reason)
    eligible = [m for m in j if m.unread]
    if not eligible:
        return Proposed(facts, 'none', (), j, a, 'Aucune notification non lue à déplacer depuis Jira.')
    chosen = latest(eligible)
    older = tuple(m for m in j if m.unread and m.uid != chosen.uid and m.received < chosen.received)
    reason = 'Assigné actuellement' if facts.assignee else 'Mention @ dans un commentaire Jira'
    if facts.assignee and facts.mentioned:
        reason += ' et mention @'
    return Proposed(facts, 'move_read' if older else 'move', (chosen,) + older, j, a,
                    reason + ' : dernier mail déplacé, anciens mails marqués lus.')


def manual_read(key: str, facts: JiraFacts, jira: list[Mail], action: list[Mail]) -> Proposed:
    original = propose(key, facts, jira, action)  # Valide aussi les objets ambigus.
    handled = action_handled(original.all_action)
    if (original.all_action and not handled) or (not handled and currently_relevant(facts, original.all_jira) and not facts.closed):
        return Proposed(facts, 'none', (), original.all_jira, original.all_action,
                        'À traiter non lu ou assigné/mentionné sans traitement confirmé : exclu du marquage manuel.')
    unread = tuple(m for m in original.all_jira if m.unread)
    return Proposed(facts, 'read_jira' if unread else 'none', unread, original.all_jira, original.all_action,
                    'Marquage manuel : dossier Jira seulement.')


@dataclass(frozen=True)
class UndoChange:
    before: Mail
    after: Mail
    kind: str


class Pilot:
    def __init__(self, jira_factory=None, outlook_factory=None, env_path=None, config_path=None):
        self.env_path = env_path or BASE / 'jira_api.env'
        self.config_path = config_path or BASE / 'jira_outlook_config.json'
        self.jira_factory = jira_factory or (lambda: JiraClient(self.env_path))
        self.outlook_factory = outlook_factory or self._outlook
        self._client = None
        self._access = None
        self.undo_journal: list['UndoChange'] = []

    def _outlook(self):
        cfg = Config.load(self.config_path)
        return WebOutlookAccess(cfg, self.config_path)

    def client(self):
        if self._client is None:
            self._client = self.jira_factory()
        return self._client

    def access(self):
        if self._access is None:
            self._access = self.outlook_factory()
        return self._access

    def inventory(self):
        access = self.access()
        return access.scan(access.jira), access.scan(access.action)

    def analyze(self, raw_key: str) -> Proposed:
        start = time.monotonic()
        key = safe_key(raw_key)
        jira, action = self.inventory()
        scanned = time.monotonic()
        facts = self.client().facts(key)
        checked = time.monotonic()
        return replace(propose(key, facts, jira, action), elapsed=checked-start,
                       outlook_elapsed=scanned-start, jira_elapsed=checked-scanned)

    def analyze_all(self) -> 'GlobalPreview':
        start = time.monotonic()
        jira, action = self.inventory()
        scanned = time.monotonic()
        unidentified = sum(m.unread and not mail_keys(m) for m in jira + action)
        keys = sorted({key for m in jira + action if m.unread for key in mail_keys(m)})
        client = self.client()
        facts, errors = client.facts_many(keys, full=True)
        checked = time.monotonic()
        plans = []
        for key in keys:
            if key in facts:
                try:
                    plans.append(propose(key, facts[key], jira, action))
                except SafetyError as exc:
                    errors[key] = str(exc)
        return GlobalPreview(tuple(plans), errors, len(jira), len(action),
                             sum(m.unread for m in jira), sum(m.unread for m in action),
                             time.monotonic()-start, scanned-start, checked-scanned, unidentified)

    def refresh_one(self, overview: 'GlobalPreview', raw_key: str, allow_new: bool = False) -> 'GlobalPreview':
        key = safe_key(raw_key)
        if not allow_new and key not in {p.facts.key for p in overview.plans}:
            raise SafetyError('Ce Jira ne figure pas dans le tableau.')
        jira, action = self.access().scan_ticket(key)
        facts = self.client().facts(key, full=True)
        plan = propose(key, facts, jira, action)
        plans = [p for p in overview.plans if p.facts.key != key] + [plan]
        errors = dict(overview.errors)
        errors.pop(key, None)
        return replace(overview, plans=tuple(sorted(plans, key=lambda p: p.facts.key)), errors=errors,
                       refreshed_keys=overview.refreshed_keys | {key})

    def review_selection(self, overview: 'GlobalPreview', keys: list[str], mode: str) -> 'SelectionPreview':
        if mode not in ('automatic', 'read') or not keys or len(set(keys)) != len(keys):
            raise SafetyError('Sélection invalide ou vide.')
        known = {p.facts.key: p for p in overview.plans}
        if any(k not in known for k in keys):
            raise SafetyError('Un ticket sélectionné est inconnu ou en erreur.')
        chosen = tuple(known[k] if mode == 'automatic' else
                       manual_read(k, known[k].facts, list(known[k].all_jira), list(known[k].all_action))
                       for k in keys)
        return SelectionPreview(mode, chosen)

    def apply_selection(self, selection: 'SelectionPreview') -> tuple[int, int]:
        active = [p for p in selection.plans if p.operation != 'none']
        if not active:
            raise SafetyError('Aucune opération à confirmer pour cette sélection.')
        jira, action = self.inventory()
        self.undo_journal = []
        completed, operations = 0, 0
        for old in active:
            try:
                self._preflight(old)
                facts = self.client().facts(old.facts.key, full=True)
                current = (propose if selection.mode == 'automatic' else manual_read)(old.facts.key, facts, jira, action)
                if current.signature != old.signature:
                    raise SafetyError('Jira ou Outlook a changé depuis l’aperçu.')
                operations += self._perform(current)
                completed += 1
            except Exception as exc:
                reason = str(exc) if isinstance(exc, SafetyError) else 'Erreur pendant la vérification ou l’écriture.'
                raise BatchStopped(old.facts.key, completed, operations, reason) from exc
        return completed, operations

    def apply(self, preview: Proposed) -> int:
        if preview.operation not in ('read', 'move', 'move_read'):
            raise SafetyError('Aucune action à appliquer.')
        jira, action = self.inventory()
        self._preflight(preview)
        current = propose(preview.facts.key, self.client().facts(preview.facts.key), jira, action)
        if current.signature != preview.signature:
            raise SafetyError('Jira ou Outlook a changé depuis l’aperçu. Refaire l’analyse.')
        self.undo_journal = []
        return self._perform(current)

    def undo(self) -> int:
        changes = self.undo_journal
        if not changes:
            raise SafetyError('Aucune action récente à annuler.')
        self.undo_journal = []  # L'annulation ne peut être rejouée, même après un échec partiel.
        access = self.access()
        executor = Executor(access, logging.getLogger('jira_web_pilot'))
        try:
            for change in changes:
                executor.checked(change.after)
            completed = 0
            for change in reversed(changes):
                if change.kind == 'move':
                    target = access.jira if change.before.folder_id == str(access.jira.EntryID) else access.action
                    executor.move(change.after, target)
                else:
                    item = executor.checked(change.after)
                    item.UnRead = change.before.unread
                    item.Save()
                    if bool(item.UnRead) != change.before.unread:
                        raise SafetyError('L’état lu/non lu n’a pas été restauré.')
                completed += 1
            return completed
        except Exception as exc:
            raise SafetyError('Annulation interrompue : contrôle Outlook nécessaire avant une nouvelle action.') from exc

    def _preflight(self, current: Proposed) -> None:
        access = self.access()
        executor = Executor(access, logging.getLogger('jira_web_pilot'))
        # Vérifier les objets Outlook avant la dernière lecture Jira et l'écriture.
        for m in current.mails:
            if m.folder_id not in (str(access.jira.EntryID), str(access.action.EntryID)):
                raise SafetyError('Un mail est sorti des dossiers autorisés.')
            executor.checked(m)

    def _perform(self, current: Proposed) -> int:
        if current.operation == 'read' and not current.facts.closed:
            raise SafetyError('Ticket ouvert : marquage automatique interdit.')
        if current.operation == 'read_jira' and not action_handled(current.all_action) and (
                current.all_action or currently_relevant(current.facts, current.all_jira) and not current.facts.closed):
            raise SafetyError('Ticket À traiter : marquage manuel interdit.')
        access = self.access()
        executor = Executor(access, logging.getLogger('jira_web_pilot'))
        if current.operation in ('move', 'move_read'):
            m = current.mails[0]
            if m.folder_id != str(access.jira.EntryID):
                raise SafetyError('Déplacement autorisé uniquement depuis Jira.')
            moved = executor.move(m, access.action)
            self.undo_journal.append(UndoChange(m, access.record(moved), 'move'))
            rest, done = current.mails[1:], 1
        else:
            rest, done = current.mails, 0
        for m in rest:
            item = executor.checked(m)
            item.UnRead = False
            item.Save()
            if bool(item.UnRead):
                raise SafetyError('Le mail n’a pas été enregistré comme lu.')
            self.undo_journal.append(UndoChange(m, access.record(item), 'read'))
            done += 1
        return done

@dataclass(frozen=True)
class GlobalPreview:
    plans: tuple[Proposed, ...]
    errors: dict[str, str]
    jira_mails: int
    action_mails: int
    jira_unread: int
    action_unread: int
    elapsed: float
    outlook_elapsed: float
    jira_elapsed: float
    unidentified: int = 0
    refreshed_keys: frozenset[str] = frozenset()


@dataclass(frozen=True)
class SelectionPreview:
    mode: str
    plans: tuple[Proposed, ...]


class BatchStopped(SafetyError):
    def __init__(self, key, completed, operations, reason):
        self.key, self.completed, self.operations = key, completed, operations
        super().__init__(f'Arrêt sur {key} après {completed} ticket(s) et au moins {operations} opération(s). '
                         f'{reason} Le ticket en cours peut avoir été partiellement modifié : vérifie Outlook avant de relancer.')


CSS = '''
:root{font:16px system-ui,-apple-system,Segoe UI,sans-serif;color:#26334a;background:#f4f7fb}
*{box-sizing:border-box}body{margin:0}.shell{max-width:900px;margin:48px auto;padding:0 24px}
header{display:flex;align-items:center;justify-content:space-between;margin-bottom:28px}
.brand{font-weight:800;letter-spacing:.03em;color:#123e63}.tag{font-size:12px;font-weight:700;color:#156a65;background:#d9f4ed;border-radius:99px;padding:8px 12px}
.card{background:white;border:1px solid #e1e9f0;border-radius:20px;box-shadow:0 12px 40px #1840680c;padding:30px;margin-bottom:18px}
h1{font-size:30px;letter-spacing:-.03em;margin:0 0 8px}h2{font-size:20px;margin:0 0 18px}p{line-height:1.55;color:#53647b}
label{font-weight:700;display:block;margin:22px 0 8px}form.row{display:flex;gap:10px}input{font:inherit;flex:1;padding:13px;border:1px solid #b8c9d9;border-radius:10px;min-width:0}
button,.button{border:0;border-radius:10px;background:#145d83;color:white;padding:13px 20px;font:inherit;font-weight:700;cursor:pointer;text-decoration:none;display:inline-block}
button:hover,.button:hover{background:#0f4a69}.quiet{background:#e8eff5;color:#29435b}.quiet:hover{background:#dae6f0}
.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin:22px 0}.stat{background:#f6f9fc;border-radius:12px;padding:16px}.stat span{display:block;color:#698095;font-size:13px}.stat strong{display:block;margin-top:6px;font-size:20px}
.good{color:#186b51}.warn{color:#975e15}.danger{color:#a53e43}.alert{background:#fff1eb;border:1px solid #ffd9c8;padding:14px 18px;border-radius:12px;color:#833e2b}
ul{padding-left:20px;color:#41556c}li{margin:8px 0}.actions{display:flex;gap:12px;flex-wrap:wrap;align-items:center}small{color:#74839a}
.ticket{border-top:1px solid #e5ebf1;padding:14px 0}.ticket strong{display:block}.ticket p{margin:5px 0}.batchrow{display:flex;align-items:center;justify-content:space-between;gap:16px}
select{font:inherit;padding:12px;border:1px solid #b8c9d9;border-radius:10px;background:white}
.shell{max-width:1450px}.toolbar{display:flex;gap:12px;flex-wrap:wrap;align-items:end;margin:20px 0}.toolbar label{margin:0;font-size:13px}.toolbar input,.toolbar select{margin-top:6px;min-width:150px}
.tablewrap{overflow-x:auto}.issues{width:100%;border-collapse:collapse;font-size:14px}.issues th,.issues td{text-align:left;border-bottom:1px solid #e4edf3;padding:10px;vertical-align:top}.issues th{color:#526a80;white-space:nowrap}.issues tr:hover{background:#f5f9fc}
.issue-title{display:block;max-width:270px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#63768c}.badge{font-size:12px;padding:4px 8px;border-radius:12px;background:#edf3f7;white-space:nowrap}.badge.todo{background:#fff0d9;color:#835315}.badge.closed{background:#ddf4eb;color:#176747}
.badge.other{display:inline-block;max-width:110px;white-space:normal}
.badge.done{background:#e4f4ed;color:#1a674b}.issues td button{padding:7px 10px;font-size:13px;white-space:nowrap}
.issues td .refresh-button{display:inline-flex;align-items:center;justify-content:center;padding:7px;width:34px;height:34px}
.refresh-button svg{width:18px;height:18px}
.header-tools{display:flex;align-items:center;gap:12px}.settings-menu{position:relative}
.settings-menu>summary{list-style:none;display:grid;place-items:center;width:42px;height:42px;border-radius:10px;background:#e8eff5;color:#29435b;cursor:pointer;font-size:26px;line-height:1}
.settings-menu>summary::-webkit-details-marker{display:none}.settings-menu>summary:hover,.settings-menu[open]>summary{background:#dae6f0}
.settings-menu>summary:focus-visible,.refresh-button:focus-visible{outline:3px solid #145d83;outline-offset:2px}
.settings-panel{position:absolute;right:0;top:calc(100% + 8px);width:min(380px,calc(100vw - 32px));z-index:5;padding:20px;background:white;border:1px solid #d6e2ed;border-radius:14px;box-shadow:0 12px 36px #18406830}
.settings-panel h2{margin:0 0 12px}.settings-panel label{margin:14px 0 6px}.settings-panel input{width:100%}
.settings-panel .setting-status{margin:8px 0;font-size:13px}.settings-panel button{margin-top:12px}
.num{text-align:right}.loading{position:fixed;inset:0;background:#fffffff2;display:none;align-items:center;justify-content:center;z-index:10;text-align:center}.loading.active{display:flex}.loading strong{font-size:24px}.mini{font-size:12px;color:#64778e}.info{background:#eaf4fa;padding:12px;border-radius:10px}
.issues th button{border:0;background:transparent;color:inherit;padding:0;font:inherit;text-align:left;cursor:pointer}.issues th button:hover,.issues th button:focus{color:#145d83;text-decoration:underline}.issues th[aria-sort="ascending"] button:after{content:" ▲"}.issues th[aria-sort="descending"] button:after{content:" ▼"}.issues tr.processed{opacity:.65}.issues tr.processed:hover{background:inherit}
.app-tabs{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:16px}.app-tabs [aria-current=page]{background:#145d83;color:white}#spec-tickets{display:block;width:min(100%,900px);font:inherit;border:1px solid #b8c9d9;border-radius:10px;padding:12px;resize:vertical}.spec-links{overflow-wrap:anywhere}.spec-download{font-size:13px;padding:6px 12px;margin:2px 6px}
.spec-shell{max-width:1720px}.spec-shell .tablewrap{overflow-x:visible}
.spec-toolbar{display:flex;flex-wrap:wrap;align-items:center;gap:10px 14px}.spec-toolbar label{margin:0}
.spec-target{display:block;margin:12px 0 0;overflow-wrap:anywhere}.spec-form-actions{display:flex;align-items:center;flex-wrap:wrap;gap:12px;margin-top:10px}
.spec-firefox-card{border:1px solid #9cbecd;background:#eaf5fb;border-radius:13px;padding:16px;margin:16px 0}.spec-firefox-card h3{margin:0 0 9px}.spec-firefox-card p{margin:7px 0}.spec-other-modes>summary{cursor:pointer;color:#29435b;font-weight:650;margin:12px 0}
.spec-batch-card{border:1px solid #b8d1e0;background:#f2f8fc;border-radius:13px;padding:16px;margin:16px 0}
.spec-table{width:100%;table-layout:fixed;border-collapse:collapse}
.spec-table thead th{background:#edf4fa;color:#3b5671;text-align:left}
.spec-table td,.spec-table th{vertical-align:top;text-align:left;padding:14px 12px;border-bottom:1px solid #e3edf6;overflow-wrap:anywhere}
.spec-table tbody th{font-size:14px}.spec-table td:nth-child(2){font-weight:600}
.spec-table p{margin:0}.spec-table ul{margin:0;padding:0;list-style:none}.spec-table li+li{border-top:1px solid #e4edf3;margin-top:10px;padding-top:10px}
.spec-table summary{cursor:pointer}.spec-table .spec-description{white-space:pre-wrap;margin-top:8px}
.spec-doc-name{display:block;margin-bottom:6px}.spec-doc-actions{display:flex;flex-wrap:wrap;align-items:center;gap:6px 10px}
.spec-doc-actions .spec-download{margin:0}.spec-upload{margin-top:7px}.spec-upload input{max-width:100%}
.spec-release-info strong{display:block}.spec-release-info span{color:#506983;font-size:14px}
@media(max-width:900px){
  .spec-table,.spec-table tbody{display:block}.spec-table colgroup{display:none}
  .spec-table thead{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}
  .spec-table tr{display:grid;grid-template-columns:minmax(85px,auto) minmax(0,1fr);gap:0 12px;margin-bottom:14px;padding:10px 12px;border:1px solid #dce8f1;border-radius:10px}
  .spec-table td,.spec-table th{min-width:0;padding:7px 0;border:0}.spec-table td:nth-child(n+3){grid-column:1 / -1}
  .spec-table td[data-label]::before{content:attr(data-label);display:block;font-weight:650;font-size:12px;color:#506983;margin-bottom:3px}
  .spec-table td.spec-release-info{display:flex;align-items:center;flex-wrap:wrap;gap:5px 10px}
}
@media(max-width:650px){.shell{margin:18px auto}.card{padding:20px}.grid{grid-template-columns:1fr}form.row{flex-direction:column}}
'''

UI_JS = '''
(()=>{const box=document.querySelector('#busy');let started;
document.querySelectorAll('form').forEach(f=>f.addEventListener('submit',()=>{if(box){box.classList.add('active');started=Date.now();setInterval(()=>{const t=box.querySelector('#seconds');if(t)t.textContent=Math.floor((Date.now()-started)/1000)+' s';},1000)}}));
const rows=[...document.querySelectorAll('.issue-row')],form=document.querySelector('#selection');if(!rows.length||!form)return;
const version=document.querySelector('#version-filter'),component=document.querySelector('#component-filter');
const kind=document.querySelector('#kind-filter'),query=document.querySelector('#query-filter');
const status=document.querySelector('#status-filter'),assigned=document.querySelector('#assigned-filter'),mentioned=document.querySelector('#mentioned-filter');
const body=document.querySelector('#issues-body');
const storageKey='jira-table-'+form.querySelector('[name=nonce]').value;
let sortColumn='key',sortDirection='asc';
const table=form.querySelector('table'),headers=[...table.tHead.rows[0].cells];
let columnOrder=headers.map((_,i)=>i);
[...table.rows].forEach(row=>[...row.cells].forEach((cell,i)=>cell.dataset.column=String(i)));
function reorder(order){[...table.rows].forEach(row=>{const cells=[...row.cells];order.forEach(i=>row.appendChild(cells.find(c=>Number(c.dataset.column)===i)))});columnOrder=order}
let dragIndex=null;
headers.forEach((head,i)=>{if(i===0||i===headers.length-1)return;
 head.addEventListener('dragstart',e=>{dragIndex=i;e.dataTransfer.setData('text/plain',String(i));e.dataTransfer.effectAllowed='move'});
 head.addEventListener('dragover',e=>{if(dragIndex!==null)e.preventDefault()});
 head.addEventListener('drop',e=>{e.preventDefault();if(dragIndex===null)return;const target=Number(head.dataset.column);if(target===0||target===headers.length-1)return;const order=columnOrder.filter(x=>x!==dragIndex);order.splice(order.indexOf(target),0,dragIndex);reorder(order);dragIndex=null;save()});
 head.addEventListener('dragend',()=>{dragIndex=null})});
const checkbox=r=>r.querySelector('input[type=checkbox]');
function save(){try{sessionStorage.setItem(storageKey,JSON.stringify({version:version.value,component:component.value,kind:kind.value,status:status.value,assigned:assigned.value,mentioned:mentioned.value,query:query.value,selected:rows.filter(r=>checkbox(r).checked).map(r=>r.dataset.key),sortColumn,sortDirection,columnOrder}))}catch(e){}}
function sortRows(){const numeric=['jira','action'];rows.sort((a,b)=>{const x=a.dataset[sortColumn],y=b.dataset[sortColumn];const result=numeric.includes(sortColumn)?Number(x)-Number(y):x.localeCompare(y,'fr',{sensitivity:'base',numeric:true});return (sortDirection==='asc'?result:-result)||a.dataset.key.localeCompare(b.dataset.key,'fr',{numeric:true})}).forEach(r=>body.appendChild(r));document.querySelectorAll('[data-sort]').forEach(b=>b.parentElement.setAttribute('aria-sort',b.dataset.sort===sortColumn?(sortDirection==='asc'?'ascending':'descending'):'none'))}
function update(){const q=query.value.toLocaleLowerCase();rows.forEach(r=>{r.hidden=!!((version.value&&!r.dataset.versions.split('|').includes(version.value))||(component.value&&!r.dataset.components.split('|').includes(component.value))||(kind.value&&r.dataset.kind!==kind.value)||(status.value&&r.dataset.status!==status.value)||(assigned.value&&r.dataset.assignee!==assigned.value)||(mentioned.value&&r.dataset.mentioned!==mentioned.value)||(q&&!r.dataset.search.toLocaleLowerCase().includes(q)))});document.querySelector('#visible-count').textContent=rows.filter(r=>!r.hidden).length;document.querySelector('#selected-count').textContent=rows.filter(r=>checkbox(r).checked).length;save()}
try{const prior=JSON.parse(sessionStorage.getItem(storageKey)||'null');if(prior){version.value=prior.version||'';component.value=prior.component||'';kind.value=prior.kind||'';status.value=prior.status||'';assigned.value=prior.assigned||'';mentioned.value=prior.mentioned||'';query.value=prior.query||'';rows.forEach(r=>{checkbox(r).checked=!checkbox(r).disabled&&prior.selected.includes(r.dataset.key)});if(['key','component','category','status','assignee','mentioned','version','jira','action','operation'].includes(prior.sortColumn))sortColumn=prior.sortColumn;if(['asc','desc'].includes(prior.sortDirection))sortDirection=prior.sortDirection;if(Array.isArray(prior.columnOrder)&&prior.columnOrder.length===headers.length&&new Set(prior.columnOrder).size===headers.length&&prior.columnOrder[0]===0&&prior.columnOrder.at(-1)===headers.length-1)reorder(prior.columnOrder)}}catch(e){}
[version,component,kind,status,assigned,mentioned,query].forEach(el=>el.addEventListener(el===query?'input':'change',update));
document.querySelectorAll('[data-sort]').forEach(b=>b.addEventListener('click',()=>{const col=b.dataset.sort;sortDirection=sortColumn===col&&sortDirection==='asc'?'desc':'asc';sortColumn=col;sortRows();update()}));
document.querySelector('#select-visible').onclick=()=>{rows.forEach(r=>{checkbox(r).checked=!r.hidden&&!checkbox(r).disabled});update()};
document.querySelector('#clear-visible').onclick=()=>{rows.forEach(r=>checkbox(r).checked=false);update()};
form.addEventListener('change',update);sortRows();update();
})();
'''


SPEC_KEY = re.compile(r'(?<![\w-])[A-Z][A-Z0-9_]*-[1-9][0-9]*(?![\w-])', re.I | re.ASCII)
SPEC_URL = re.compile(r"""https?://[^\s<>"'\[\]|{}]+""", re.I)
SPEC_LIMIT = 200


def specification_keys(raw: str) -> list[str]:
    keys = list(dict.fromkeys(m.group().upper() for m in SPEC_KEY.finditer(raw)))
    if not keys:
        raise SafetyError('Colle au moins un numéro Jira, par exemple ABC-123.')
    if len(keys) > SPEC_LIMIT:
        raise SafetyError(f'Limite de {SPEC_LIMIT} tickets par recherche.')
    return [safe_key(k) for k in keys]


class CommentHTML(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.urls = []
        self.texts = []

    def handle_starttag(self, tag, attrs):
        if tag == 'a':
            self.urls.extend(v for k, v in attrs if k == 'href' and v)

    def handle_data(self, data):
        self.texts.append(data)


def comment_values(body):
    if isinstance(body, str):
        parser = CommentHTML()
        try:
            parser.feed(body)
            parser.close()
        except ValueError:
            yield body
        else:
            yield from parser.urls
            yield from parser.texts
        return
    pending = [body]
    while pending:
        node = pending.pop()
        if not isinstance(node, dict):
            continue
        if isinstance(node.get('text'), str):
            yield node['text']
        attrs = node.get('attrs')
        if isinstance(attrs, dict):
            for k in ('href', 'url'):
                if isinstance(attrs.get(k), str):
                    yield attrs[k]
        for k in ('content', 'marks'):
            if isinstance(node.get(k), list):
                pending.extend(reversed(node[k]))


def alfresco_links(body) -> list[str]:
    links = {}
    for value in comment_values(body):
        for match in SPEC_URL.finditer(value):
            url = match.group().rstrip('.,;:!?')
            while url.endswith(')') and url.count(')') > url.count('('):
                url = url[:-1]
            if '\\' in url or any(ord(c) < 32 or ord(c) == 127 for c in url):
                continue
            try:
                part = urlsplit(url)
                host = part.hostname or ''
                port = part.port
            except ValueError:
                continue
            path = unquote(part.path).casefold()
            if not host or part.username is not None or part.password is not None:
                continue
            # Quick Share links may use a host with no "alfresco" label.
            quick_share = re.search(r'/share/s/[^/?]+(?:/)?$', path)
            workspace_share = re.match(r'^/preview/s/[^/?]+(?:/|[?]|$)', unquote(part.fragment), re.I)
            if (not re.search(r'(^|[.-])alfresco([.-]|$)', host, re.I)
                    and not re.search(r'/(alfresco(?:-service)?(?:/|$)|share/page(?:/|$))', path)
                    and not quick_share and not workspace_share and not spec_export.legacy_filename(part.path)):
                continue
            key = (part.scheme.lower(), host.lower(), port, part.path, part.query, part.fragment)
            links.setdefault(key, url)
    return list(links.values())


def specification_results(client, keys: list[str]) -> list[tuple]:
    results = []
    for key in keys:
        try:
            found = {}
            for row in client.comments(key, allow_structured=True):
                comment_id = str(row.get('id') or '')
                for url in alfresco_links(row['body']):
                    if url not in found or (not found[url] and comment_id.isascii() and comment_id.isdigit()):
                        found[url] = comment_id if comment_id.isascii() and comment_id.isdigit() else ''
            results.append((key, list(found.items()), ''))
        except SafetyError as exc:
            msg = str(exc).replace(' : aucun déplacement.', '.').replace(' : aucune opération.', '.')
            results.append((key, [], msg))
    return results


ALFRESCO_CONTENT_API = '/alfresco/api/-default-/public/alfresco/versions/1'
ALFRESCO_NODE_ID = spec_export.ALFRESCO_NODE_ID


def alfresco_download_url(url: str) -> str | None:
    """Recognize a direct HTTPS URL or build one on the same origin; do not fetch here."""
    if chr(92) in url or any(c.isspace() or ord(c) < 32 for c in url):
        return None
    try:
        part = urlsplit(url)
        if part.scheme != 'https' or not part.hostname or part.username is not None or part.password is not None:
            return None
        _ = part.port  # Reject malformed URL ports.
    except ValueError:
        return None

    legacy_name = spec_export.legacy_filename(part.path)
    if legacy_name:
        if part.query:  # Keep gated or signed URLs as browser links only, without copying queries into the batch.
            return None
        endpoint = part.path.rsplit('/', 1)[0] + '/' + quote(legacy_name, safe='')
        return urlunsplit((part.scheme, part.netloc, endpoint, '', ''))

    shared = re.fullmatch(r'/share/s/([A-Za-z0-9_-]{1,128})/?', part.path, re.I)
    if not shared:
        shared = re.fullmatch(r'/preview/s/([A-Za-z0-9_-]{1,128})/?(?:[?].*)?', part.fragment, re.I)
    if shared:
        endpoint = f'{ALFRESCO_CONTENT_API}/shared-links/{shared.group(1)}/content'
    elif re.fullmatch(r'/share/page/(?:site/[^/]+/)?document-details/?', part.path, re.I):
        try:
            refs = parse_qs(part.query, max_num_fields=100).get('nodeRef', [])
        except ValueError:
            return None
        node = re.fullmatch('workspace://SpacesStore/(' + ALFRESCO_NODE_ID + ')', refs[0]) if len(refs) == 1 else None
        if not node:
            return None
        endpoint = f'{ALFRESCO_CONTENT_API}/nodes/{node.group(1)}/content'
    else:
        return None
    return urlunsplit((part.scheme, part.netloc, endpoint, 'attachment=true', ''))


@dataclass
class SpecificationRun:
    nonce: str
    raw: str
    base: str
    results: list
    metadata: dict
    grouping: str
    created: float
    notices: tuple[str, ...] = ()
    retry: tuple[str, ...] = ()
    retry_server: str = ''
    retry_mode: str = ''
    firefox: spec_firefox.BrowserBatch | None = None

    def links(self):
        for key, links, _ in self.results:
            for url, comment in links:
                yield key, url, comment

    def origins(self):
        return sorted({spec_export.origin(download) for _, url, _ in self.links()
                       if (download := alfresco_download_url(url))})

    def firefox_urls(self, approved=''):
        targets = {}
        for _, url, _ in self.links():
            canonical = alfresco_download_url(url)
            if canonical and spec_firefox.browser_filename(canonical):
                server = spec_export.origin(canonical)
                if spec_export.valid_server(server) and (not approved or approved == server):
                    targets.setdefault(canonical, url)
        return targets

    def file_targets(self, url):
        targets = {}
        identity = alfresco_download_url(url) or url
        for key, linked, comment in self.links():
            if (alfresco_download_url(linked) or linked) != identity:
                continue
            metadata = self.metadata[key]
            project, releases = metadata.project, metadata.releases
            if self.grouping == 'ticket':
                group = (key,)
            elif self.grouping == 'project':
                group = (spec_export.project_folder(project),)
            else:
                group = (spec_export.project_folder(project), key)
            for release in releases or ('',):
                targets.setdefault(release, []).append({
                    'ticket': key, 'projet Jira': project or None, 'commentaire': comment, 'dossier attendu': '/'.join(group),
                })
        return targets

    def store(self, root, url, path, filename):
        notices = []
        for release, refs in self.file_targets(url).items():
            try:
                groups = [tuple(ref['dossier attendu'].split('/')) for ref in refs]
                dest, created = spec_export.store(root, release, groups[0], path, filename, refs, groups)
                notices.append(('Enregistré : ' if created else 'Déjà présent, références mises à jour : ') + dest)
            except (spec_export.ExportError, OSError) as exc:
                detail = str(exc) if isinstance(exc, spec_export.ExportError) else 'Vérifie le dossier et son index.'
                notices.append(f'Classement impossible pour {release or "Sans release Jira"} : {detail}')
        return notices


def specifications_page(csrf: str, raw='', results=None, base='', error='', menu='', run=None, root=None, grouping='nested', server='', download_mode='direct') -> bytes:
    esc = html.escape
    output = ''
    grouping = run.grouping if run else grouping
    hidden = (f'<input type="hidden" name="csrf" value="{esc(csrf)}">'
              f'<input type="hidden" name="nonce" value="{esc(run.nonce)}">') if run else ''
    link_index = 0
    if results is not None:
        total = sum(len(links) for _, links, _ in results)
        output = f'<section class="card"><h2>{total} lien(s) sur {len(results)} ticket(s)</h2>'
        if run and total:
            output += f'<p>Dossier local : <code>{esc(str(root))}</code></p>'
            output += ('<p class="mini">Un fichier identique n’est gardé qu’une fois par release. '
                       'Un fichier « renvoi … .txt » indique qu’un document identique est déjà classé, pas un échec. '
                       'L’index de la release conserve tous les tickets liés.</p>')
            firefox_links = run.firefox_urls()
            firefox_servers = sorted({spec_export.origin(url) for url in firefox_links})
            if firefox_servers:
                output += (f'<div hidden id="jira-firefox-bridge" data-nonce="{esc(run.nonce)}" '
                           f'data-csrf="{esc(csrf)}" data-servers="{esc(json.dumps(firefox_servers))}"></div>'
                           '<section class="spec-firefox-card"><h3>Télécharger avec Firefox</h3>'
                           '<p>Dans la barre de Firefox, clique sur <strong>Extensions</strong> (la pièce de puzzle), '
                           'puis sur <strong>Jira Outlook – Télécharger le lot</strong>.</p>'
                           '<p>Dans le panneau qui s’ouvre, clique sur <strong>Télécharger et classer le lot</strong>. '
                           'Tu n’as pas besoin du bouton Edge.</p>'
                           f'<p class="mini">{len(firefox_links)} lien(s) direct(s) compatible(s). '
                           'Si Jira Outlook n’apparaît pas dans le menu Extensions, le module Firefox n’est pas chargé.</p></section>')
            else:
                output += ('<p class="info">Aucun lien direct compatible avec le module Firefox dans ces résultats. '
                           'Les liens d’origine restent disponibles dans le tableau.</p>')
            sites = run.origins()
            if sites:
                if len(sites) == 1:
                    target = sites[0]
                    origin_control = (f'<input type="hidden" name="origin" value="{esc(target)}">'
                                      f'<span>Depuis <strong>{esc(urlsplit(target).netloc)}</strong></span>')
                else:
                    options = ''.join(
                        f'<option value="{esc(site)}"{" selected" if site == server else ""}>{esc(site)}</option>'
                        for site in sites)
                    origin_control = ('<label for="spec-origin">Serveur des documents</label>'
                                      '<select id="spec-origin" name="origin" required>'
                                      f'<option value="">Choisir le serveur</option>{options}</select>')
                output += ('<details class="spec-other-modes"><summary>Autres modes de téléchargement (dont Edge)</summary>'
                           f'<div class="spec-batch-card"><form class="spec-toolbar" method="post" action="/spec-batch">{hidden}'
                           f'{origin_control}<button name="mode" value="edge">Télécharger le lot avec Edge</button>'
                           '<button class="quiet" name="mode" value="direct">Télécharger et classer le lot sans Edge</button></form>'
                           '<p class="mini">Pour un portail qui demande une connexion : lance une fois '
                           '<code>Installer_Mode_Edge.bat</code>, puis choisis le mode Edge. Connecte-toi dans '
                           'la fenêtre qui s’ouvre si le portail te le demande. Le lot se classe ensuite ici.</p></div></details>')
            else:
                output += '<p class="info">Ce lot ne contient pas de lien téléchargeable automatiquement. Ouvre les liens dans le tableau.</p>'
        if run and run.notices:
            output += '<ul class="info">' + ''.join(f'<li>{esc(n)}</li>' for n in run.notices) + '</ul>'
            if run.retry:
                output += (f'<form class="spec-form-actions" method="post" action="/spec-batch">{hidden}'
                           '<button name="retry" value="1">Réessayer seulement les fichiers non classés</button>'
                           '</form>')
        output += ('<div class="tablewrap"><table class="spec-table" role="table">'
                   '<colgroup><col style="width:9%"><col style="width:23%"><col style="width:32%">'
                   '<col style="width:13%"><col style="width:23%"></colgroup><thead><tr>'
                   '<th scope="col">Ticket</th><th scope="col">Titre</th><th scope="col">Description</th>'
                   '<th scope="col">Projet / Release</th><th scope="col">Spécifications</th></tr></thead><tbody>')
        for key, links, failure in results:
            browse = f'{base}/browse/{quote(key)}' if base else ''
            ref = (f'<a href="{esc(browse, quote=True)}" target="_blank" rel="noopener noreferrer">{esc(key)}</a>'
                   if browse else esc(key))
            metadata = run.metadata[key] if run else SpecificationMetadata()
            project_label = metadata.project or 'Non renseigné ou ambigu'
            release_label = ', '.join(metadata.releases) if metadata.releases else 'Sans release Jira'
            if metadata.unavailable:
                release_label += ' (lecture impossible)'
            description = metadata.description.strip()
            if len(description) > 155 or '\n' in description:
                preview = ' '.join(description.split())[:150]
                description_cell = (f'<details><summary>{esc(preview)}…</summary>'
                                    f'<p class="spec-description">{esc(description[:16000])}</p>'
                                    + ('<p>Ouvre le ticket Jira pour la suite.</p>' if len(description) > 16000 else '')
                                    + '</details>')
            else:
                description_cell = esc(description) or '—'
            title = esc(metadata.title) or '—'
            output += (f'<tr><th scope="row">{ref}</th><td>{title}</td>'
                       f'<td data-label="Description">{description_cell}</td>'
                       f'<td class="spec-release-info" data-label="Projet / Release"><strong>{esc(project_label)}</strong> '
                       f'<span>{esc(release_label)}</span></td><td data-label="Spécifications">')
            if failure:
                output += f'<p class="alert">{esc(failure)}</p>'
            elif not links:
                output += '<p>Aucun lien Alfresco trouvé dans les commentaires accessibles.</p>'
            else:
                output += '<ul class="spec-links">'
                for number, (url, comment) in enumerate(links, 1):
                    anchor = ''
                    if browse and comment:
                        src = f'{browse}?focusedCommentId={comment}#comment-{comment}'
                        anchor = (f' <a class="mini" href="{esc(src, quote=True)}" target="_blank" '
                                  'rel="noopener noreferrer">Voir le commentaire</a>')
                    display = urlsplit(url)
                    label = spec_export.legacy_filename(display.path) or f'Ouvrir le document {number}'
                    site_label = display.hostname or ''
                    transfer = alfresco_download_url(url)
                    download = (f' <a class="button quiet spec-download" href="{esc(transfer, quote=True)}" '
                                'target="_blank" rel="noopener noreferrer">Télécharger</a>') if transfer else ''
                    manual = ''
                    if run:
                        manual = (f'<details class="spec-upload"><summary>Classer un fichier déjà téléchargé</summary>'
                                  f'<form method="post" action="/spec-import" enctype="multipart/form-data">{hidden}'
                                  f'<input type="hidden" name="index" value="{link_index}">'
                                  f'<input type="file" name="document" aria-label="Fichier pour {esc(key)}" required> '
                                  '<button class="quiet">Classer ce fichier</button></form></details>')
                    link_index += 1
                    output += (f'<li><a class="spec-doc-name" href="{esc(url, quote=True)}" target="_blank" '
                               f'rel="noopener noreferrer" title="{esc(site_label)}">{esc(label)}</a>'
                               f'<div class="spec-doc-actions">{download}{anchor}</div>{manual}</li>')
                output += '</ul>'
            output += '</td></tr>'
        output += '</tbody></table></div></section>'
    alert = f'<p class="alert">{esc(error)}</p>' if error else ''
    mode_hint = ' avec Edge' if download_mode == 'edge' else ' sans navigateur'
    download_search = (f'<button type="submit" name="download_server" value="{esc(server)}">Rechercher et télécharger{mode_hint}</button>'
                       f'<span class="mini">Serveur mémorisé : {esc(urlsplit(server).netloc)}</span>') if server else ''
    form = (f'<section class="card"><h1>Spécifications</h1><p>Retrouve les liens Alfresco dans les commentaires Jira. '
            f'Aucune modification dans Jira ou Outlook. Le bouton Télécharger utilise ton accès Alfresco. '
            f'Si le téléchargement direct ne répond pas, ouvre le lien d’origine.</p>{alert}'
            f'<form action="/specifications" method="post" autocomplete="off">'
            f'<input type="hidden" name="csrf" value="{esc(csrf, quote=True)}">'
            '<label for="spec-tickets">Tickets Jira</label><textarea id="spec-tickets" name="tickets" rows="5" '
            f'maxlength="24000" placeholder="ABC-123, ABC-456" required>{esc(raw)}</textarea>'
            '<p class="mini">Colle les numéros ou liens Jira, séparés par des retours à la ligne, des espaces ou des virgules.</p>'
            '<label for="spec-grouping">Sous-dossiers</label>'
            '<select id="spec-grouping" name="grouping">'
            f'<option value="nested"{" selected" if grouping == "nested" else ""}>Par projet puis par ticket</option>'
            f'<option value="project"{" selected" if grouping == "project" else ""}>Par projet</option>'
            f'<option value="ticket"{" selected" if grouping == "ticket" else ""}>Par ticket</option>'
            '</select>'
            '<div class="spec-form-actions"><button type="submit">Rechercher les liens Alfresco</button></div>'
            + (f'<details class="spec-other-modes"><summary>Raccourci d’un autre mode mémorisé</summary>'
               f'<div class="spec-form-actions">{download_search}</div></details>' if download_search else '')
            + '</form></section>')
    return render(form + output, menu, active='specs')


def render(content: str, header_menu: str = '', active='table') -> bytes:
    right = f'<div class="header-tools"><span class="tag">Analyse locale</span>{header_menu}</div>'
    nav = ''.join(f'<a href="{href}" class="button quiet"{" aria-current=page" if active == tab else ""}>{label}</a>'
                  for tab, href, label in (('table', '/table', 'Tableau Jira'), ('specs', '/specifications', 'Spécifications')))
    shell = 'shell spec-shell' if active == 'specs' else 'shell'
    doc = f'''<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Jira · Outlook</title><style>{CSS}</style><script src="/app.js" defer></script></head><body><main class="{shell}"><header><span class="brand">JIRA · OUTLOOK</span>{right}</header><nav class="app-tabs" aria-label="Sections">{nav}</nav>{content}<small>Interface locale sur cet ordinateur</small></main><div id="busy" class="loading"><div><strong>Traitement en cours…</strong><p>La page affichera le résultat à la fin. <span id="seconds">0 s</span></p></div></div></body></html>'''
    return doc.encode('utf-8')


def settings_menu(csrf: str, mention_name: str, jira_name: str, key_configured: bool) -> str:
    esc = html.escape
    current_name = mention_name or jira_name
    name_status = ('Nom @ personnalisé : configuré.' if mention_name else
                   f'Nom @ personnalisé : non configuré. Nom Jira utilisé : {esc(jira_name)}.' if jira_name else
                   'Nom @ : non configuré.')
    key_status = 'Clé API actuelle : configurée.' if key_configured else 'Clé API : non configurée. Saisis-la ci-dessous.'
    return (f'<details class="settings-menu"><summary aria-label="Paramètres" title="Paramètres">⚙</summary>'
            f'<div class="settings-panel"><h2>Paramètres</h2><p class="setting-status">{name_status}</p>'
            f'<p class="setting-status">{key_status}</p><form action="/settings" method="post" autocomplete="off">'
            f'<input type="hidden" name="csrf" value="{esc(csrf, quote=True)}">'
            '<label for="mention-name">Nom reconnu après @</label>'
            f'<input id="mention-name" name="mention_name" value="{esc(current_name, quote=True)}" maxlength="100">'
            '<label for="new-token">Nouvelle clé API (laisser vide pour conserver l’actuelle)</label>'
            '<input id="new-token" name="new_token" type="password" autocomplete="new-password">'
            '<button>Enregistrer</button></form></div></details>')


def home(error='', csrf='', env_path=None) -> bytes:
    msg = f'<p class="alert">{html.escape(error)}</p>' if error else ''
    menu = ''
    if csrf and env_path:
        try:
            _, token = read_env(env_path, require_token=False)
        except SafetyError:
            token = ''
        menu = settings_menu(csrf, read_mention_name(env_path), '', bool(token))
    return render(f'<section class="card"><h1>Analyse indisponible</h1>{msg}<a class="button" href="/analyze">Réessayer</a></section>', menu)


def summary(plan: Proposed, nonce: str, csrf: str) -> bytes:
    f = plan.facts
    name = html.escape(f.key)
    status = html.escape(f.status)
    assigned = 'Oui' if f.assignee else 'Non'
    mentioned = 'Oui' if f.mentioned else 'Non' if f.mentioned is False else 'Non examinée'
    count = len(plan.mails)
    operation = ('Marquer lus' if plan.operation == 'read' else
                 'Déplacer vers A traiter et marquer les anciens lus' if plan.operation == 'move_read' else
                 'Déplacer vers A traiter' if plan.operation == 'move' else 'Aucune opération')
    rows = ''.join('<li>' + html.escape(m.subject[:140]) + ' · ' + ('Jira' if m in plan.all_jira else 'A traiter') + ' · ' + html.escape(m.received.isoformat()) + '</li>' for m in plan.mails)
    button = (f'<form method="post" action="/apply"><input type="hidden" name="nonce" value="{html.escape(nonce)}"><input type="hidden" name="csrf" value="{html.escape(csrf)}"><button type="submit">Confirmer pour ce ticket</button></form>' if count else '')
    return render(f'''<section class="card"><h1>{name}</h1><p>Lecture actuelle de Jira et inventaire Outlook. Rien n’a été modifié. Analyse : {plan.elapsed:.1f} s (Outlook {plan.outlook_elapsed:.1f} s · Jira {plan.jira_elapsed:.1f} s).</p><div class="grid"><div class="stat"><span>Statut Jira</span><strong>{status}</strong></div><div class="stat"><span>Assigné à toi</span><strong>{assigned}</strong></div><div class="stat"><span>Mention @ confirmée</span><strong>{mentioned}</strong></div></div><h2>{operation} · {count} mail(s)</h2><p>{html.escape(plan.note)}</p>{'<ul>'+rows+'</ul>' if rows else ''}<div class="actions">{button}<a class="button quiet" href="/">Retour</a></div></section>''')


def action_text(p: Proposed) -> str:
    if p.operation == 'read':
        return f'Lire {len(p.mails)}'
    if p.operation in ('move', 'move_read'):
        return f'Déplacer 1' + (f' · lire {len(p.mails)-1}' if len(p.mails) > 1 else '')
    return 'Aucune'


def table_page(view: GlobalPreview, nonce: str, csrf: str, base_url: str,
               processed: frozenset[str] = frozenset(), undo_available: bool = False,
               mention_name: str = '', jira_name: str = '', key_configured: bool = True) -> bytes:
    esc = html.escape
    versions = sorted({v for p in view.plans for v in p.facts.versions}, key=norm)
    components = sorted({v for p in view.plans for v in p.facts.components}, key=norm)
    statuses = sorted({p.facts.status for p in view.plans}, key=norm)
    def options(values):
        return ''.join(f'<option value="{esc(v, quote=True)}">{esc(v)}</option>' for v in values)
    def row(index, p):
        f = p.facts
        done = action_handled(p.all_action)
        kind = ('closed' if f.closed else 'done' if done else
                'todo' if currently_relevant(f, p.all_jira) or p.all_action else 'other')
        label = {'closed': 'Fermé', 'done': 'Traité', 'todo': 'À traiter',
                 'other': 'Sans action automatique'}[kind]
        mention_label = 'Oui' if f.mentioned is True else 'Non' if f.mentioned is False else 'Non vérifié'
        assigned = 'Oui' if f.assignee else 'Non'
        j, a = sum(m.unread for m in p.all_jira), sum(m.unread for m in p.all_action)
        link = f'{base_url}/browse/{quote(f.key)}' if base_url else ''
        name = (f'<a href="{esc(link, quote=True)}" target="_blank" rel="noopener noreferrer">{esc(f.key)}</a>'
                if link else esc(f.key))
        title = f'<span class="issue-title" title="{esc(f.title, quote=True)}">{esc(f.title)}</span>' if f.title else ''
        was_processed = f.key in processed
        checked = ' checked' if p.operation != 'none' and not was_processed else ''
        disabled = ' disabled' if was_processed else ''
        operation = 'Traité · actualiser' if was_processed else action_text(p)
        component_text = ', '.join(f.components) if f.components else 'Aucun'
        version_text = ', '.join(f.versions) if f.versions else 'Aucune' if f.version_known else 'Non disponible'
        searchable = esc(' '.join((f.key, f.title, component_text, label, f.status, assigned,
                                   mention_label, version_text, str(j), str(a), operation)), quote=True)
        return (f'<tr class="issue-row{" processed" if was_processed else ""}" data-key="{esc(f.key, quote=True)}" '
                f'data-kind="{kind}" data-category="{esc(label, quote=True)}" '
                f'data-status="{esc(f.status, quote=True)}" data-assignee="{assigned}" '
                f'data-mentioned="{mention_label}" data-component="{esc(component_text, quote=True)}" '
                f'data-components="{esc("|".join(f.components), quote=True)}" '
                f'data-version="{esc(version_text, quote=True)}" data-versions="{esc("|".join(f.versions), quote=True)}" '
                f'data-jira="{j}" data-action="{a}" data-operation="{esc(operation, quote=True)}" data-search="{searchable}">'
                f'<td><input type="checkbox" name="ticket" value="{esc(f.key)}" aria-label="Sélectionner {esc(f.key)}"{checked}{disabled}></td>'
                f'<td><strong>{name}</strong>{title}</td><td>{esc(component_text)}</td>'
                f'<td><span class="badge {kind}">{label}</span></td><td>{esc(f.status)}</td>'
                f'<td>{assigned}</td><td>{mention_label}</td><td>{esc(version_text)}</td>'
                f'<td class="num">{j}</td><td class="num">{a}</td>'
                f'<td title="{esc(p.note, quote=True)}">{esc(operation)}</td>'
                f'<td><button type="submit" form="refresh-{index}" class="quiet refresh-button" '
                f'aria-label="Mettre à jour {esc(f.key, quote=True)}" title="Mettre à jour {esc(f.key, quote=True)}">'
                '<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" '
                'stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
                '<path d="M20 11a8 8 0 1 0-2.3 6.3"/><path d="M20 4v7h-7"/></svg></button></td></tr>')
    rows = ''.join(row(i, p) for i, p in enumerate(view.plans))
    refresh_forms = ''.join(f'<form id="refresh-{i}" action="/refresh" method="post">'
                            f'<input type="hidden" name="nonce" value="{esc(nonce)}">'
                            f'<input type="hidden" name="csrf" value="{esc(csrf)}">'
                            f'<input type="hidden" name="ticket" value="{esc(p.facts.key)}"></form>'
                            for i, p in enumerate(view.plans))
    errors = ''.join(f'<li><strong>{esc(k)}</strong> : {esc(v)}</li>' for k, v in sorted(view.errors.items()))
    headers = [('key','Jira et titre'),('component','Composant'),('category','Catégorie'),
               ('status','Statut Jira'),('assignee','Assigné'),('mentioned','@ toi'),
               ('version','Version ciblée'),('jira','Jira · non lus'),('action','À traiter · non lus'),
               ('operation','Action proposée')]
    headings = ('<th>Choix</th>' + ''.join(f'<th aria-sort="none" draggable="true" title="Glisser pour déplacer">'
               f'<button type="button" data-sort="{k}" aria-label="Trier par {label}">{label}</button></th>'
               for k, label in headers) + '<th>Màj</th>')
    stale = ('<p class="alert">Tableau conservé sans nouvelle analyse. Les chiffres des lignes déjà traitées '
             'datent de l’analyse initiale ; utilise l’icône de mise à jour sur leur ligne ou Nouvelle analyse.</p>') if processed else ''
    partial_refresh = ('<p class="mini">Mise à jour limitée aux tickets choisis ; les totaux globaux '
                       'datent de l’analyse initiale.</p>' if view.refreshed_keys else '')
    missing_versions = ('<p class="alert">Impossible d’identifier le champ « Version ciblée » dans Jira.</p>'
                        if view.plans and not any(p.facts.version_known for p in view.plans) else '')
    undo = (f'<form action="/undo-review" method="post"><input type="hidden" name="csrf" value="{esc(csrf)}">'
            '<button class="quiet">Annuler la dernière action</button></form>' if undo_available else '')
    menu = settings_menu(csrf, mention_name, jira_name, key_configured)
    fallback_note = (f'Le nom Jira « {esc(jira_name)} » est utilisé automatiquement.' if jira_name
                     else 'Ouvre Paramètres pour l’indiquer.')
    setting_notice = (f'<p class="mini">Nom @ personnalisé non configuré. {fallback_note}</p>'
                      if not mention_name else '')
    key_notice = ('<p class="alert">Clé API Jira non configurée. Ouvre Paramètres en haut à droite pour l’ajouter.</p>'
                  if not key_configured else '')
    return render(f'''<section class="card"><h1>Vue globale · {len(view.plans)+len(view.errors)} Jira distincts</h1>
<p>{view.jira_mails} mails dans Jira ({view.jira_unread} non lus) · {view.action_mails} dans À traiter ({view.action_unread} non lus). Analyse {view.elapsed:.1f} s.</p>
{setting_notice}{key_notice}{partial_refresh}
{stale}{missing_versions}
{f'<p class="alert">{view.unidentified} notification(s) non lue(s) sans numéro Jira identifiable : laissée(s) intacte(s).</p>' if view.unidentified else ''}
<p class="info">Une notification lue dans « À traiter » indique un ticket traité. Le marquage manuel concerne seulement les mails non lus du dossier Jira ; il ne déplace aucun mail.</p>
<div class="toolbar">
<label for="version-filter">Version ciblée<select id="version-filter"><option value="">Toutes</option>{options(versions)}</select></label>
<label for="component-filter">Composant<select id="component-filter"><option value="">Tous</option>{options(components)}</select></label>
<label for="kind-filter">Catégorie<select id="kind-filter"><option value="">Toutes</option><option value="closed">Fermés</option><option value="todo">À traiter</option><option value="done">Traités</option><option value="other">Sans action automatique</option></select></label>
<label for="status-filter">Statut Jira<select id="status-filter"><option value="">Tous</option>{options(statuses)}</select></label>
<label for="assigned-filter">Assigné<select id="assigned-filter"><option value="">Tous</option><option>Oui</option><option>Non</option></select></label>
<label for="mentioned-filter">@ toi<select id="mentioned-filter"><option value="">Tous</option><option>Oui</option><option>Non</option><option>Non vérifié</option></select></label>
<label for="query-filter">Rechercher<input id="query-filter" placeholder="Toutes les colonnes"></label></div>
<form action="/ticket" method="post" class="actions"><input type="hidden" name="csrf" value="{esc(csrf)}">
<label for="ticket-lookup">Un Jira précis<input id="ticket-lookup" name="ticket" placeholder="ABC-123" maxlength="64" required></label><button>Analyser ce Jira</button></form>{undo}
<p><span id="visible-count">{len(view.plans)}</span> Jira affichés · <span id="selected-count">0</span> sélectionnés</p>
<form id="selection" action="/review" method="post"><input type="hidden" name="nonce" value="{esc(nonce)}"><input type="hidden" name="csrf" value="{esc(csrf)}">
<div class="actions"><button id="select-visible" type="button" class="quiet">Tout sélectionner</button><button id="clear-visible" type="button" class="quiet">Tout désélectionner</button></div>
<p class="mini">Tout sélectionner choisit les lignes affichées par les filtres ; Tout désélectionner efface tous les choix. Clique sur un en-tête pour trier, glisse-le pour déplacer la colonne.</p>
<div class="actions" style="margin:16px 0 20px"><button name="mode" value="automatic">Vérifier les actions proposées</button><button name="mode" value="read" class="quiet">Marquer comme lu · vérifier</button><a class="button quiet" href="/analyze">Nouvelle analyse</a></div>
<div class="tablewrap"><table class="issues"><thead><tr>{headings}</tr></thead><tbody id="issues-body">{rows}</tbody></table></div></form>{refresh_forms}
{'<h2>Jira en erreur · '+str(len(view.errors))+'</h2><ul>'+errors+'</ul>' if errors else ''}</section>''', menu)


def review_page(selection: SelectionPreview, nonce: str, csrf: str) -> bytes:
    active = [p for p in selection.plans if p.operation != 'none']
    excluded = [p for p in selection.plans if p.operation == 'none']
    esc = html.escape
    title = 'Actions proposées' if selection.mode == 'automatic' else 'Marquage manuel · dossier Jira uniquement'
    def row(p):
        move = p.operation in ('move', 'move_read')
        read_mails = p.mails[1:] if move else p.mails
        jira_ids = {m.uid for m in p.all_jira}
        j = sum(m.uid in jira_ids for m in read_mails)
        a = len(read_mails)-j
        mails = ''.join(f'<li>{esc(m.subject[:140])} · {"Jira" if m.uid in jira_ids else "À traiter"} · {esc(m.received.isoformat())}</li>' for m in p.mails)
        return f'<li><strong>{esc(p.facts.key)}</strong> · {esc(action_text(p))} · Jira : {j} lu(s), À traiter : {a} lu(s). <span class="mini">{esc(p.note)}</span><details><summary>Voir les {len(p.mails)} mails concernés</summary><ul>{mails}</ul></details></li>'
    rows = ''.join(row(p) for p in active)
    noops = ''.join(f'<li>{esc(p.facts.key)} : {esc(p.note)}</li>' for p in excluded)
    reads = sum(len(p.mails)-(1 if p.operation in ('move','move_read') else 0) for p in active)
    moves = sum(p.operation in ('move','move_read') for p in active)
    button = f'<form action="/apply" method="post"><input type="hidden" name="nonce" value="{esc(nonce)}"><input type="hidden" name="csrf" value="{esc(csrf)}"><button>Confirmer : {reads} mail(s) à marquer lus, {moves} à déplacer</button></form>' if active else ''
    return render(f'<section class="card"><h1>Confirmation · {esc(title)}</h1><p>Rien n’a encore été modifié. {len(active)} Jira avec action · {reads} mail(s) à marquer lus · {moves} à déplacer.</p><ul>{rows}</ul>{"<h2>Exclus ou sans action</h2><ul>"+noops+"</ul>" if noops else ""}<div class="actions">{button}<a class="button quiet" href="/table">Retour au tableau</a></div></section>')


class Handler(BaseHTTPRequestHandler):
    pilot = Pilot()
    pending = None
    overview = None
    processed = frozenset()
    result_page = None
    undo_pending = None
    csrf = secrets.token_urlsafe(32)
    spec_run = None
    spec_root = BASE / 'Spécifications'
    spec_state = BASE / '.jira_specs_state.json'

    def log_message(self, fmt, *args):
        # Pas de contenu des tickets ou du jeton dans les logs HTTP.
        return

    def response(self, body: bytes, status=200):
        self.send_response(status)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        # Firefox MV3 uses the page's network context for the local bridge.
        # Permit only this application's own origin, and only on these views.
        csp = "default-src 'none'; style-src 'unsafe-inline'; script-src 'self'; form-action 'self'; base-uri 'none'"
        if self.path in ('/specifications', '/spec-batch', '/spec-import', '/spec-firefox-result'):
            csp += "; connect-src 'self'"
        self.send_header('Content-Security-Policy', csp)
        self.end_headers()
        self.wfile.write(body)

    def spec_json(self, value, status=200):
        body = json.dumps(value, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.end_headers()
        return self.wfile.write(body)

    def redirect(self, path: str):
        self.send_response(303)
        self.send_header('Location', path)
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Content-Length', '0')
        self.end_headers()

    def allowed(self):
        host = self.headers.get('Host', '')
        origin = self.headers.get('Origin', '')
        port = self.server.server_port
        return host == f'127.0.0.1:{port}' and (not origin or origin == f'http://127.0.0.1:{port}')

    def do_GET(self):
        if not self.allowed():
            return self.response(home('Adresse non autorisée.'), 403)
        if self.path == '/spec-firefox-result' and type(self).spec_run:
            return self.show_spec_run(type(self).spec_run)
        if self.path == '/specifications':
            previous, grouping = spec_export.load_state(self.spec_state)
            return self.response(specifications_page(self.csrf, previous, menu=self.specifications_menu(), grouping=grouping,
                                                      server=spec_export.approved_server(self.spec_state),
                                                      download_mode=spec_export.saved_download_mode(self.spec_state)))
        if self.path in ('/', '/analyze'):
            if self.path == '/analyze' or not type(self).overview or time.monotonic()-type(self).overview[2] >= 1800:
                try:
                    view = self.pilot.analyze_all()
                except Exception:
                    try:
                        read_env(self.pilot.env_path)
                    except SafetyError as exc:
                        return self.response(home(str(exc), self.csrf, self.pilot.env_path), 500)
                    return self.response(home('Analyse impossible. Vérifie Jira et Outlook puis réessaie.',
                                              self.csrf, self.pilot.env_path), 500)
                type(self).overview = (secrets.token_urlsafe(32), view, time.monotonic())
                type(self).pending = None
                type(self).processed = frozenset()
            return self.redirect('/table')
        if self.path == '/app.js':
            body = UI_JS.encode('utf-8')
            self.send_response(200)
            self.send_header('Content-Type', 'text/javascript; charset=utf-8')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'no-store')
            self.end_headers()
            return self.wfile.write(body)
        if self.path == '/table' and type(self).overview and time.monotonic()-type(self).overview[2] < 1800:
            nonce, view, _ = type(self).overview
            client = self.pilot.client()
            me = getattr(client, '_me', None)
            jira_name = me.get('displayName', '') if isinstance(me, dict) else ''
            try:
                _, token = read_env(self.pilot.env_path, require_token=False)
            except SafetyError:
                token = ''
            return self.response(table_page(view, nonce, self.csrf, getattr(client, 'url', ''),
                                            type(self).processed, bool(self.pilot.undo_journal),
                                            read_mention_name(self.pilot.env_path), jira_name, bool(token)))
        if self.path == '/undo-review' and type(self).undo_pending and self.pilot.undo_journal:
            nonce, _ = type(self).undo_pending
            return self.response(render(f'<section class="card"><h1>Annuler la dernière action</h1><p>{len(self.pilot.undo_journal)} modification(s) Outlook seront inversées après vérification. Si un mail a changé, l’annulation sera refusée.</p><form action="/undo" method="post"><input type="hidden" name="csrf" value="{self.csrf}"><input type="hidden" name="nonce" value="{nonce}"><button>Confirmer l’annulation</button></form><a href="/table">Retour au tableau</a></section>'))
        if self.path == '/review-page' and type(self).pending and isinstance(type(self).pending[1], SelectionPreview) and time.monotonic()-type(self).pending[2] < 1800:
            nonce, selection, _ = type(self).pending
            return self.response(review_page(selection, nonce, self.csrf))
        if self.path == '/review-page' and type(self).overview:
            return self.redirect('/table')
        if self.path == '/result' and type(self).result_page:
            return self.response(type(self).result_page)
        if self.path == '/table':
            return self.redirect('/')
        return self.response(home('Adresse inconnue.'), 404)

    def specifications_menu(self):
        try:
            _, token = read_env(self.pilot.env_path, require_token=False)
        except SafetyError:
            token = ''
        return settings_menu(self.csrf, read_mention_name(self.pilot.env_path), '', bool(token))

    def find_specifications(self, form):
        raw = form.get('tickets', [''])[0]
        menu = self.specifications_menu()
        if form.get('csrf', [''])[0] != self.csrf:
            return self.response(specifications_page(self.csrf, error='Formulaire invalide.', menu=menu), 403)
        try:
            if len(raw) > 24000:
                raise SafetyError('Liste trop longue.')
            keys = specification_keys(raw)
            grouping = spec_export.valid_grouping(form.get('grouping', [''])[0])
            notices = ()
            try:
                spec_export.save_state(self.spec_state, keys, grouping)
            except (spec_export.ExportError, OSError):
                notices = ('Impossible de mémoriser la liste localement.',)
            client = self.pilot.client()
            results = specification_results(client, keys)
            metadata = {}
            for key, links, _ in results:
                try:
                    metadata[key] = client.specification_metadata(key)
                except (SafetyError, AttributeError):
                    metadata[key] = SpecificationMetadata(unavailable=True)
            type(self).spec_run = SpecificationRun(secrets.token_urlsafe(24), raw, getattr(client, 'url', ''),
                                                   results, metadata, grouping, time.monotonic(), notices)
        except SafetyError as exc:
            return self.response(specifications_page(self.csrf, raw[:24000], error=str(exc), menu=menu), 400)
        except Exception:
            return self.response(specifications_page(self.csrf, raw, error='Recherche impossible. Vérifie la connexion Jira.', menu=menu), 500)
        run = type(self).spec_run
        requested = form.get('download_server', [''])[0]
        if requested:
            approved = spec_export.approved_server(self.spec_state)
            if approved == requested and approved in run.origins():
                return self.download_spec_run(run, approved, spec_export.saved_download_mode(self.spec_state))
            run.notices += ('Aucun fichier compatible sur le serveur mémorisé. Vérifie les résultats avant de lancer le lot.',)
        return self.show_spec_run(run, menu=menu)

    def show_spec_run(self, run, menu=None):
        return self.response(specifications_page(self.csrf, run.raw, run.results, run.base,
                                                  menu=menu if menu is not None else self.specifications_menu(),
                                                  run=run, root=self.spec_root, server=spec_export.approved_server(self.spec_state),
                                                      download_mode=spec_export.saved_download_mode(self.spec_state)))

    def authorized_spec_run(self, csrf, nonce):
        run = type(self).spec_run
        if (csrf != self.csrf or not run or nonce != run.nonce or time.monotonic() - run.created >= 3600):
            raise SafetyError('Recherche expirée ou formulaire invalide. Relance la recherche.')
        return run

    def spec_batch(self, form):
        run = self.authorized_spec_run(form.get('csrf', [''])[0], form.get('nonce', [''])[0])
        if form.get('retry', [''])[0] == '1':
            if not run.retry or run.retry_server not in run.origins() or run.retry_mode not in ('edge', 'direct'):
                raise SafetyError('Aucun téléchargement à reprendre.')
            run.notices = ()
            return self.download_spec_run(run, run.retry_server, run.retry_mode, retry=True)
        approved = form.get('origin', [''])[0]
        if approved not in run.origins():
            raise SafetyError('Choisis un serveur Alfresco proposé dans les résultats.')
        run.notices = ()
        mode = 'edge' if form.get('mode', [''])[0] == 'edge' else 'direct'
        try:
            spec_export.save_state(self.spec_state, specification_keys(run.raw), run.grouping, approved, mode)
        except (spec_export.ExportError, OSError):
            run.notices += ('Impossible de mémoriser le serveur localement.',)
        return self.download_spec_run(run, approved, mode)

    def download_spec_run(self, run, approved, mode='direct', retry=False):
        remaining = set(run.retry) if retry else None
        run.retry = ()
        run.retry_server, run.retry_mode = approved, mode
        usable = {}
        for _, url, _ in run.links():
            download = alfresco_download_url(url)
            if download and spec_export.origin(download) == approved and (remaining is None or download in remaining):
                usable.setdefault(download, url)
        if len(usable) > spec_export.MAX_BATCH:
            run.notices = (f'Ce lot dépasse {spec_export.MAX_BATCH} fichiers uniques. Relance avec une liste plus courte.',)
            return self.show_spec_run(run)
        notices = list(run.notices)
        downloaded, reused, failed = set(), set(), set()

        def keep(download, path, filename):
            outcomes = run.store(self.spec_root, usable[download], path, filename)
            notices.extend(outcomes)
            if not outcomes or any(result.startswith('Classement impossible') for result in outcomes):
                failed.add(download)
            elif any(result.startswith('Enregistré : ') for result in outcomes):
                downloaded.add(download)
            else:
                reused.add(download)

        def failure(download, detail):
            failed.add(download)
            url = usable[download]
            key = next(key for key, linked, _ in run.links() if linked == url)
            filename = spec_export.legacy_filename(urlsplit(url).path)
            label = f'{key} / {filename}' if filename else key
            notices.append(f'Échec : {label} : {detail}')

        if mode == 'edge':
            try:
                for url, detail in spec_edge.fetch_batch(approved, list(usable), keep).items():
                    failure(url, detail)
            except (spec_export.ExportError, OSError) as exc:
                notices.append(str(exc) if isinstance(exc, spec_export.ExportError) else 'Impossible d’utiliser le dossier local d’Edge.')
        else:
            for download in usable:
                with tempfile.TemporaryDirectory(prefix='jira-spec-') as tmp:
                    path = Path(tmp) / 'document'
                    try:
                        filename = spec_export.download(path, download, approved)
                        keep(download, path, filename)
                    except (spec_export.ExportError, OSError) as exc:
                        detail = str(exc) if isinstance(exc, spec_export.ExportError) else 'Écriture du fichier impossible.'
                        failure(download, detail)
        successful = downloaded | reused
        skipped = len(usable) - len(successful) - len(failed)
        run.retry = tuple(url for url in usable if url not in successful)
        counts = (f'{len(downloaded)} nouveau(x), {len(reused)} déjà présent(s), '
                  f'{len(failed)} en échec, {skipped} non tenté(s).')
        run.notices = (f'Lot : {len(successful)} fichier(s) classé(s) ou déjà présent(s) sur {len(usable)}.',
                       counts, *notices)
        return self.show_spec_run(run)

    def spec_firefox(self, form):
        def value(name):
            return form.get(name, [''])[0]
        try:
            run = self.authorized_spec_run(value('csrf'), value('nonce'))
            if self.path == '/spec-firefox-plan':
                approved = value('server')
                if not approved or not spec_export.valid_server(approved):
                    raise SafetyError('Serveur non reconnu.')
                urls = run.firefox_urls(approved)
                if not 0 < len(urls) <= spec_export.MAX_BATCH:
                    raise SafetyError('Aucun lien direct compatible, ou plus de 40 fichiers sur ce serveur.')
                if run.firefox is not None:
                    raise SafetyError('Un lot Firefox est déjà ouvert. Relance une recherche pour repartir.')
                run.firefox = spec_firefox.BrowserBatch(approved, urls)
                run.notices = ()
                return self.spec_json({'token': run.firefox.token, 'jobs': list(run.firefox.jobs())})

            batch = run.firefox
            if not batch or not secrets.compare_digest(batch.token, value('batch')):
                raise SafetyError('Lot Firefox inconnu ou expiré.')
            if self.path == '/spec-firefox-finish':
                total = len(batch.urls)
                message = f'Firefox : {batch.classified} fichier(s) classé(s) ou déjà présent(s) sur {total}.'
                run.notices = (message, *batch.failed, *batch.notes)
                run.firefox = None
                return self.spec_json({'message': message})

            raw_index = value('index')
            if not re.fullmatch(r'[0-9]{1,2}', raw_index) or not 0 <= int(raw_index) < len(batch.urls):
                raise SafetyError('Document non reconnu.')
            index = int(raw_index)
            if index in batch.received:
                raise SafetyError('Document déjà traité.')
            url = list(batch.urls.values())[index]
            key = next(key for key, linked, _ in run.links() if linked == url)
            label = spec_export.legacy_filename(urlsplit(url).path) or 'document'
            reason = value('failure')[:160]
            classified = False
            if not reason:
                try:
                    path, filename = batch.staged_file(index, value('filename'), value('mime'), value('final_url'))
                    outcomes = run.store(self.spec_root, url, path, filename)
                    batch.notes.extend(outcomes)
                    classified = bool(outcomes) and all(not result.startswith('Classement impossible') for result in outcomes)
                    if not classified:
                        reason = 'Le fichier reçu n’a pas été classé.'
                except (spec_export.ExportError, OSError, ValueError) as exc:
                    reason = str(exc) if isinstance(exc, spec_export.ExportError) else 'Le fichier local est indisponible.'
            if reason:
                batch.failed.append(f'Échec : {key} / {label} : {reason}')
            batch.classified += int(classified)
            batch.received.add(index)
            return self.spec_json({'classified': classified})
        except (SafetyError, spec_export.ExportError) as exc:
            return self.spec_json({'error': str(exc)}, 400)

    def spec_import(self):
        length = int(self.headers.get('Content-Length', '0'))
        ctype = self.headers.get('Content-Type', '')
        if (not 0 < length <= spec_export.MAX_FILE + 65536 or len(ctype) > 512 or
                '\r' in ctype or '\n' in ctype or self.headers.get_content_type() != 'multipart/form-data'):
            raise SafetyError('Fichier manquant ou taille supérieure à 64 Mio.')
        msg = BytesParser(policy=email_policy).parsebytes(
            b'Content-Type: ' + ctype.encode('ascii') + b'\r\n\r\n' + self.rfile.read(length))
        parts = {}
        for field in msg.iter_parts():
            name = field.get_param('name', header='content-disposition')
            if name not in ('csrf', 'nonce', 'index', 'document') or name in parts or field.is_multipart():
                raise SafetyError('Formulaire de classement invalide.')
            parts[name] = field
        if set(parts) != {'csrf', 'nonce', 'index', 'document'}:
            raise SafetyError('Formulaire de classement incomplet.')
        def value(name):
            raw = parts[name].get_payload(decode=True)
            if len(raw) > 128:
                raise SafetyError('Formulaire de classement invalide.')
            return raw.decode('ascii')
        run = self.authorized_spec_run(value('csrf'), value('nonce'))
        index = value('index')
        links = list(run.links())
        if not index.isascii() or not index.isdecimal() or not 0 <= int(index) < len(links):
            raise SafetyError('Document non reconnu.')
        file = parts['document']
        filename, data = file.get_filename(), file.get_payload(decode=True)
        if not filename or not data or len(data) > spec_export.MAX_FILE:
            raise SafetyError('Fichier vide ou taille supérieure à 64 Mio.')
        with tempfile.TemporaryDirectory(prefix='jira-spec-') as tmp:
            path = Path(tmp) / 'document'
            path.write_bytes(data)
            run.notices = tuple(run.store(self.spec_root, links[int(index)][1], path, filename))
        return self.show_spec_run(run)

    def do_POST(self):
        if not self.allowed() or self.path not in ('/preview', '/preview-batch', '/all', '/review', '/apply',
                                                   '/refresh', '/ticket', '/settings', '/undo-review', '/undo', '/specifications',
                                                   '/spec-batch', '/spec-import', '/spec-firefox-plan',
                                                   '/spec-firefox-file', '/spec-firefox-finish'):
            return self.response(home('Adresse non autorisée.'), 403)
        try:
            if self.path == '/spec-import':
                return self.spec_import()
            length = int(self.headers.get('Content-Length', '-1'))
            if not 0 <= length <= 131072:
                raise SafetyError('Requête invalide.')
            form = parse_qs(self.rfile.read(length).decode('utf-8'), keep_blank_values=True)
            if self.path == '/specifications':
                return self.find_specifications(form)
            if self.path == '/spec-batch':
                return self.spec_batch(form)
            if self.path in ('/spec-firefox-plan', '/spec-firefox-file', '/spec-firefox-finish'):
                return self.spec_firefox(form)
            if self.path in ('/refresh', '/ticket', '/settings', '/undo-review', '/undo'):
                if form.get('csrf', [''])[0] != self.csrf:
                    raise SafetyError('Formulaire invalide.')
                if self.path == '/settings':
                    save_settings(self.pilot.env_path, form.get('mention_name', [''])[0], form.get('new_token', [''])[0])
                    self.pilot._client = None
                    type(self).overview = None
                    type(self).pending = None
                    return self.redirect('/')
                if self.path in ('/refresh', '/ticket'):
                    overview = type(self).overview
                    if not overview or time.monotonic()-overview[2] >= 1800:
                        raise SafetyError('Analyse expirée ; relance-la.')
                    if self.path == '/refresh' and form.get('nonce', [''])[0] != overview[0]:
                        raise SafetyError('Tableau expiré ; relance l’analyse.')
                    key = safe_key(form.get('ticket', [''])[0])
                    view = self.pilot.refresh_one(overview[1], key, allow_new=self.path == '/ticket')
                    type(self).overview = (overview[0], view, time.monotonic())
                    type(self).pending = None
                    type(self).processed -= frozenset((key,))
                    return self.redirect('/table')
                if self.path == '/undo-review':
                    if not self.pilot.undo_journal:
                        raise SafetyError('Aucune action récente à annuler.')
                    type(self).undo_pending = (secrets.token_urlsafe(32), time.monotonic())
                    return self.redirect('/undo-review')
                undo = type(self).undo_pending
                type(self).undo_pending = None
                if not undo or time.monotonic()-undo[1] > 600 or form.get('nonce', [''])[0] != undo[0]:
                    raise SafetyError('Annulation expirée.')
                count = self.pilot.undo()
                type(self).overview = None
                type(self).processed = frozenset()
                type(self).result_page = render(f'<section class="card"><h1>Action annulée</h1><p>{count} modification(s) restaurée(s).</p><a class="button" href="/">Revoir le tableau</a></section>')
                return self.redirect('/result')
            if self.path == '/preview':
                ticket = form.get('ticket', [''])[0]
                plan = self.pilot.analyze(ticket)
                nonce = secrets.token_urlsafe(32)
                type(self).pending = (nonce, plan, time.monotonic())
                return self.response(summary(plan, nonce, self.csrf))
            if self.path in ('/all', '/preview-batch'):
                view = self.pilot.analyze_all()
                nonce = secrets.token_urlsafe(32)
                type(self).overview = (nonce, view, time.monotonic())
                type(self).pending = None
                type(self).processed = frozenset()
                type(self).result_page = None
                return self.redirect('/table')
            if self.path == '/review':
                if form.get('csrf', [''])[0] != self.csrf:
                    raise SafetyError('Formulaire invalide.')
                overview = type(self).overview
                if not overview or time.monotonic()-overview[2] > 1800 or form.get('nonce', [''])[0] != overview[0]:
                    raise SafetyError('Analyse expirée ; recommence.')
                keys = form.get('ticket', [])
                if set(keys) & type(self).processed:
                    raise SafetyError('Ticket déjà traité : relance l’analyse avant de le sélectionner.')
                selection = self.pilot.review_selection(overview[1], keys, form.get('mode', [''])[0])
                nonce = secrets.token_urlsafe(32)
                type(self).pending = (nonce, selection, time.monotonic())
                return self.redirect('/review-page')
            if form.get('csrf', [''])[0] != self.csrf:
                raise SafetyError('Confirmation invalide ; refais l’aperçu.')
            pending = type(self).pending
            type(self).pending = None  # Une confirmation ne peut être rejouée.
            if not pending or form.get('nonce', [''])[0] != pending[0] or time.monotonic() - pending[2] > (1800 if isinstance(pending[1], SelectionPreview) else 600):
                raise SafetyError('Aperçu expiré ; refais l’analyse.')
            start = time.monotonic()
            if isinstance(pending[1], SelectionPreview):
                try:
                    completed, count = self.pilot.apply_selection(pending[1])
                finally:
                    # Après une erreur, le ticket interrompu peut avoir changé :
                    # bloquer toute la sélection jusqu'à la prochaine analyse.
                    type(self).processed |= frozenset(p.facts.key for p in pending[1].plans if p.operation != 'none')
                detail = f'{count} opération(s) effectuée(s) sur {completed} ticket(s).'
            else:
                count = self.pilot.apply(pending[1])
                detail = f'{count} opération(s) effectuée(s) pour {html.escape(pending[1].facts.key)}.'
                type(self).processed |= frozenset((pending[1].facts.key,))
            undo_button = (f'<form action="/undo-review" method="post"><input type="hidden" name="csrf" value="{self.csrf}"><button class="quiet">Annuler la dernière action</button></form>' if self.pilot.undo_journal else '')
            type(self).result_page = render(f'<section class="card"><h1>Terminé</h1><p>{detail} Vérification et application : {time.monotonic()-start:.1f} s.</p><div class="actions"><a class="button quiet" href="/table">Retour au tableau</a><a class="button quiet" href="/analyze">Nouvelle analyse</a>{undo_button}</div></section>')
            return self.redirect('/result')
        except BatchStopped as exc:
            self.response(render(f'<section class="card"><h1>Traitement arrêté</h1><p class="alert">{html.escape(str(exc))}</p><a class="button quiet" href="/table">Retour au tableau</a></section>'), 409)
        except (SafetyError, UnicodeError, ValueError) as exc:
            self.response(home(str(exc), self.csrf, self.pilot.env_path), 400)
        except Exception:
            self.response(home('Une erreur a arrêté le traitement. Vérifie Outlook avant de réessayer.',
                               self.csrf, self.pilot.env_path), 500)


def choose_files() -> tuple[Path, Path]:
    """Premier démarrage guidé ; ne jamais afficher le jeton dans le navigateur."""
    settings = BASE / '.jira_web_paths.json'
    try:
        saved = json.loads(settings.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        saved = {}
    env = BASE / 'jira_api.env'
    config = BASE / 'jira_outlook_config.json'
    if not env.is_file():
        env = Path(saved.get('env', '')) if saved.get('env') else env
    if not config.is_file():
        config = Path(saved.get('config', '')) if saved.get('config') else config
    if not env.is_file() or not config.is_file():
        from tkinter import Tk, filedialog, messagebox, simpledialog
        root = Tk()
        root.withdraw()
        try:
            if not env.is_file():
                existing = messagebox.askyesnocancel('Connexion Jira',
                    'As-tu déjà un fichier jira_api.env ?\nOui : choisir ce fichier.\nNon : saisir une nouvelle connexion Jira.', parent=root)
                if existing is None:
                    raise SafetyError('Configuration Jira annulée.')
                if existing:
                    selected = filedialog.askopenfilename(title='Choisir jira_api.env', filetypes=[('Fichiers env', '*.env'), ('Tous les fichiers', '*.*')], parent=root)
                    if not selected:
                        raise SafetyError('Sélection Jira annulée.')
                    env = Path(selected)
                else:
                    url = simpledialog.askstring('Adresse Jira', 'Adresse HTTPS de Jira (sans numéro de ticket) :', parent=root)
                    token = simpledialog.askstring('Jeton Jira', 'Colle ton jeton personnel Jira :', parent=root, show='*')
                    if not url or not token:
                        raise SafetyError('Connexion Jira incomplète.')
                    if '\n' in url or '\r' in url or '\n' in token or '\r' in token:
                        raise SafetyError('Adresse ou jeton invalide.')
                    tmp = BASE / '.jira_api_new.tmp'
                    try:
                        tmp.write_text(f'JIRA_BASE_URL={url.strip()}\nJIRA_TOKEN={token.strip()}\n', encoding='utf-8')
                        read_env(tmp)
                        tmp.replace(BASE / 'jira_api.env')
                    finally:
                        tmp.unlink(missing_ok=True)
                    env = BASE / 'jira_api.env'
            read_env(env, require_token=not config.is_file())
            if not config.is_file():
                existing = messagebox.askyesnocancel('Dossiers Outlook',
                    'As-tu déjà un fichier jira_outlook_config.json ?\nOui : choisir ce fichier.\nNon : sélectionner le dossier Jira dans Outlook.', parent=root)
                if existing is None:
                    raise SafetyError('Configuration Outlook annulée.')
                if existing:
                    selected = filedialog.askopenfilename(title='Choisir jira_outlook_config.json', filetypes=[('Fichiers JSON', '*.json')], parent=root)
                    if not selected:
                        raise SafetyError('Sélection Outlook annulée.')
                    config = Path(selected)
                else:
                    try:
                        import win32com.client
                        ns = win32com.client.Dispatch('Outlook.Application').GetNamespace('MAPI')
                        messagebox.showinfo('Dossier Jira', 'Dans Outlook, sélectionne le dossier qui reçoit les notifications Jira.', parent=root)
                        folder = ns.PickFolder()
                    except Exception as exc:
                        raise SafetyError('Sélection Outlook impossible.') from exc
                    if folder is None:
                        raise SafetyError('Sélection Outlook annulée.')
                    children = WebOutlookAccess.children(folder)
                    matches = [f for f in children if norm(f.Name) == norm('A traiter')]
                    if len(matches) != 1:
                        action_name = simpledialog.askstring('Dossier À traiter',
                            'Nom du sous-dossier À traiter, directement sous le dossier choisi :', parent=root)
                        if not action_name:
                            raise SafetyError('Sous-dossier À traiter non indiqué.')
                        matches = [f for f in children if norm(f.Name) == norm(action_name)]
                    if len(matches) != 1:
                        raise SafetyError('Sous-dossier À traiter absent ou ambigu : aucune configuration créée.')
                    me = JiraClient(env).get('/rest/api/2/myself')
                    name = me.get('displayName')
                    if not isinstance(name, str) or not name.strip():
                        raise SafetyError('Nom Jira non disponible pour la configuration.')
                    cfg = Config(user_name=name.strip(), jira_name=str(folder.Name), action_name=str(matches[0].Name),
                                 entry_id=str(folder.EntryID), store_id=str(folder.StoreID), folder_path=str(folder.FolderPath))
                    cfg.save(BASE / 'jira_outlook_config.json')
                    config = BASE / 'jira_outlook_config.json'
        finally:
            root.destroy()
    # L'identité du compte est déjà validée au moment de la lecture.
    read_env(env, require_token=False)
    Config.load(config)
    try:
        settings.write_text(json.dumps({'env': str(env.resolve()), 'config': str(config.resolve())}), encoding='utf-8')
    except OSError:
        pass  # L'interface fonctionne ; seule la mémorisation du chemin échoue.
    return env, config



def open_in_firefox(url: str) -> bool:
    for name in ('ProgramFiles', 'ProgramFiles(x86)', 'LOCALAPPDATA'):
        root = os.environ.get(name)
        if root:
            for suffix in (('Mozilla Firefox', 'firefox.exe'), ('Programs', 'Mozilla Firefox', 'firefox.exe')):
                exe = Path(root).joinpath(*suffix)
                if exe.is_file():
                    try:
                        subprocess.Popen([str(exe), '-new-tab', url])
                        return True
                    except OSError:
                        continue
    try:
        subprocess.Popen(['firefox.exe', '-new-tab', url])
        return True
    except OSError:
        return False

def main():
    if sys.platform != 'win32':
        print('Ce programme doit être lancé sur Windows avec Outlook classique.')
        return 1
    print('Vérification des fichiers Jira et Outlook...', flush=True)
    try:
        env, config = choose_files()
    except SafetyError as exc:
        print(exc)
        return 1
    Handler.pilot = Pilot(env_path=env, config_path=config)
    server = HTTPServer(('127.0.0.1', 0), Handler)
    url = f'http://127.0.0.1:{server.server_port}/'
    print(f'[4/4] Interface prête : {url}', flush=True)
    print('Le navigateur va s’ouvrir. Si ce n’est pas le cas, ouvre l’adresse ci-dessus.', flush=True)
    print('Fermer cette fenêtre arrête l’interface.', flush=True)
    if os.environ.get('JIRA_OUTLOOK_BROWSER') == 'firefox':
        if not open_in_firefox(url + 'specifications'):
            print(f'Firefox n’a pas démarré. Ouvre cette adresse dans Firefox : {url}specifications', flush=True)
    else:
        try:
            os.startfile(url)
        except OSError:
            try:
                webbrowser.open(url)
            except Exception:
                pass  # L’adresse locale reste visible pour ouvrir l’interface.
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
