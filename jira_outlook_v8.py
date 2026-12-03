#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Outlook classique / Jira. Python 3.10+, pywin32, beautifulsoup4.
Composants séparés dans un fichier autonome ; aucun accès réseau/Jira.
Les fonctions de planification/parsing sont utilisables sans Windows ni Outlook.
"""
from __future__ import annotations

import json
import hashlib
import hmac
import secrets
import time
import re
import sys
import sqlite3
import atexit
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field, replace
from datetime import datetime, timezone
from pathlib import Path

BASE = Path(__file__).resolve().parent
VERSION = 'v8.6 — 2026-10-21 — Détection des champs et mentions HTML'
# Révision des règles : invalide les anciens résultats, dont les faux rejets.
PARSER_BUILD = 'v8.6-html-fragments-1'
KEY_RE = re.compile(r"(?<![A-Z0-9_])([A-Z][A-Z0-9_]*-\d+)(?![A-Z0-9_])", re.I)
PRIMARY_KEY_RE = re.compile(r'^\s*(?:(?:re|fw|fwd|tr)\s*:\s*)*\[jira\]\s*'
    r'(?:(?:mises? a jour de|updates? (?:for|to)|creation de|created)\s+)?'
    r'\(?([a-z][a-z0-9_]*-\d+)\b')
RECEIVED_UTC = 'http://schemas.microsoft.com/mapi/proptag/0x0E060040'
MESSAGE_FLAGS = 'http://schemas.microsoft.com/mapi/proptag/0x0E070003'
UNREAD_FILTER = '@SQL="urn:schemas:httpmail:read" = 0'


class SafetyError(Exception):
    """Situation empêchant une décision ou une écriture fiable."""


def norm(value):
    s = unicodedata.normalize('NFKD', str(value or ''))
    return re.sub(r'\s+', ' ', ''.join(c for c in s if not unicodedata.combining(c)).casefold()).strip()


def ticket_of(subject):
    keys = ticket_keys(subject)
    if len(keys) == 1:
        return next(iter(keys))
    primary = PRIMARY_KEY_RE.match(norm(subject))
    return primary.group(1).upper() if primary else None


def ticket_keys(subject):
    return set(k.upper() for k in KEY_RE.findall(subject or ''))


def mail_keys(record):
    # Les références du titre ne sont pas des tickets possédant ce mail.
    # Si l'objet ne permet pas de choisir un principal, protéger tous les cités.
    return {record.ticket} if record.ticket else ticket_keys(record.subject)


def mapi_utc(value):
    """PT_SYSTIME est UTC ; le tzinfo ajouté par COM ne définit pas sa sémantique."""
    if not isinstance(value, datetime):
        raise SafetyError('Date MAPI invalide')
    return value.replace(tzinfo=timezone.utc)


def outlook_local(value):
    """ReceivedTime par nom intégré est une heure LOCALE, dans Table et MailItem.
    La marque tzinfo du wrapper COM ne remplace pas cette sémantique.
    Convertit selon le fuseau Windows ; refuse les heures locales ambiguës/inexistantes.
    """
    if not isinstance(value, datetime):
        raise SafetyError('Date ReceivedTime invalide')
    local = value.replace(tzinfo=None)
    fields = (local.year, local.month, local.day, local.hour, local.minute, local.second)
    candidates = set()
    try:
        for is_dst in (-1, 0, 1):
            candidate = time.mktime(fields + (0, 0, is_dst))
            if tuple(time.localtime(candidate)[:6]) == fields:
                candidates.add(candidate)
    except (ValueError, OverflowError, OSError) as exc:
        raise SafetyError('Date locale non convertible') from exc
    if len(candidates) != 1:
        raise SafetyError('Date locale ambiguë ou inexistante : analyse refusée')
    return datetime.fromtimestamp(candidates.pop(), timezone.utc).replace(microsecond=local.microsecond)


def metadata_check(expected, actual):
    fields = ('entry_id', 'store_id', 'folder_id', 'subject', 'received', 'unread')
    changed = []
    for field in fields:
        before, after = getattr(expected, field), getattr(actual, field)
        equal = before == after
        extra = {}
        if field == 'received':
            try:
                extra['delta_s'] = (after - before).total_seconds()
                extra['delta_available'] = True
            except (TypeError, ValueError):
                extra['delta_available'] = False
        elif isinstance(before, str) and isinstance(after, str):
            extra = dict(expected_len=len(before), actual_len=len(after),
                         entry_case_equal=before.upper() == after.upper(),
                         fold_equal=norm(before) == norm(after),
                         prefix_related=before.startswith(after) or after.startswith(before),
                         whitespace_equal=' '.join(before.split()) == ' '.join(after.split()))
        elif field == 'unread':
            extra = dict(expected_unread=bool(before), actual_unread=bool(after))
        DIAG.emit('METADATA', expected, field=field, equal=equal, **extra)
        if not equal:
            changed.append(field)
    if changed:
        raise SafetyError('Métadonnées différentes entre lectures Outlook : ' + ', '.join(changed))


def align_entry_id(expected, actual, namespace):
    """CompareEntryIDs vérifie l'objet, pas la représentation courte/longue.
    Garde l'ID de la table dans le snapshot pour ses clés et les relectures.
    Aucun autre champ n'est normalisé ; les métadonnées restent contrôlées.
    """
    if expected.entry_id == actual.entry_id:
        return actual
    if expected.store_id != actual.store_id:
        metadata_check(expected, actual)  # Refuse un changement de magasin.
    try:
        same_item = namespace.CompareEntryIDs(expected.entry_id, actual.entry_id)
    except Exception as exc:
        DIAG.error(exc, 'entry_compare', expected)
        raise SafetyError('Identité Outlook impossible à vérifier') from exc
    DIAG.emit('IDENTITY', expected, stage='entry_compare', equal=same_item is True,
              expected_len=len(expected.entry_id), actual_len=len(actual.entry_id))
    if same_item is not True:
        raise SafetyError('Identité Outlook différente entre les lectures')
    return replace(actual, entry_id=expected.entry_id)


def stamp(value):
    """Même convention pour toutes les dates ; refuse de deviner un fuseau."""
    if not isinstance(value, datetime):
        raise SafetyError('Date ReceivedTime invalide')
    if value.tzinfo is not None:
        return value.astimezone(timezone.utc)
    return value


# --- Diagnostic : liste blanche, aucune donnée libre -----------------------
DIAG_EVENTS = frozenset(('SESSION', 'CONFIG', 'CACHE', 'ANALYSIS_START', 'SCAN_START',
    'SCAN_ROW', 'SCAN_END', 'RAW_DATE', 'CONTENT_START', 'CONTENT_OK', 'METADATA',
    'PARSER_INPUT', 'ASSIGNMENT', 'MENTION', 'STATE', 'ERROR', 'TICKET_SKIP',
    'TICKET_RESULT', 'REJECTION', 'PLAN', 'CONFIRM', 'REVALIDATE', 'WRITE', 'SUMMARY', 'JOURNAL', 'PROPERTY', 'IDENTITY', 'STATE_PROBE', 'STATE_CANDIDATE'))
DIAG_ENUMS = frozenset(('fermes', 'a_traiter', 'jira', 'action', 'unknown', 'table', 'item',
    'unread', 'targeted', 'all', 'content', 'assignment', 'mention', 'state', 'metadata',
    'snapshot', 'execute', 'main', 'info', 'warning', 'error', 'OTHER', 'NONE',
    'COM', 'OS', 'DEPENDENCY', 'METADATA_DIFF', 'DATE', 'HTML_CONTAINER',
    'ASSIGN_MULTIPLE', 'ASSIGN_AMBIGUOUS', 'STATE_MISSING', 'STATE_UNKNOWN',
    'EQUAL_DATES', 'TICKET_AMBIGUOUS', 'DUPLICATE', 'FILTER', 'FOLDER', 'TABLE', 'CHANGED',
    'CONTENT', 'mark', 'move', 'cancel', 'approved', 'no_ops', 'complete', 'added', 'removed',
    'old_or_equal', 'older_than_relevant', 'ambiguous_ticket', 'excluded',
    'entry_id', 'store_id', 'folder_id', 'subject', 'received', 'unread',
    'html', 'body', 'content_loaded', 'closed', 'other_state', 'relevant',
    'not_relevant', 'current_kept', 'INACCESSIBLE', 'get_item', 'mail_class',
    'parent', 'subject', 'receivedtime', 'unread', 'htmlbody', 'body',
    'entry_compare', 'IDENTITY_DIFF', 'table_count', 'table_array', 'table_eof',
    'label', 'badge', 'free', 'STATE_MULTIPLE', 'STATE_CONFLICT', 'STATE_UNSAFE',
    'missing', 'ambiguous', 'unsafe', 'approved_tickets', 'retry', 'hit', 'miss', 'disabled', 'cache', 'revision', 'unknown_state',
    'open_state', 'reopened_state', 'resolved_state', 'delivered_state',
    'rejected_state', 'verified_state', 'progress_state', 'analysis_state',
    'waiting_state', 'approval_state', 'ready_state', 'done_state', 'todo_state'))
DIAG_FIELDS = frozenset(('mail', 'ticket', 'role', 'stage', 'source', 'filter', 'mode',
    'code', 'hresult', 'com_code', 'level', 'result', 'count', 'rows', 'tickets',
    'mark', 'back', 'incoming', 'warnings', 'blocked', 'subject_len', 'html_len',
    'body_len', 'ticket_count', 'unread', 'has_html', 'has_body', 'name_in_html',
    'name_in_body', 'name_after_strike', 'assignment_labels', 'comment_headings',
    'update_headings', 'struck_tags', 'author_markers', 'matches', 'rows_found',
    'skipped_sections', 'field', 'equal', 'delta_s', 'delta_available',
    'expected_len', 'actual_len', 'expected_unread', 'actual_unread', 'aware',
    'offset_s', 'microsecond', 'entry_case_equal', 'fold_equal', 'prefix_related',
    'whitespace_equal', 'present', 'valid', 'cached', 'major', 'minor', 'patch',
    'windows', 'build', 'schema', 'analyses', 'confirmed', 'error_count',
    'initial_count', 'final_count', 'count_exact', 'ended', 'scope', 'before_rows',
    'after_rows', 'outside_added', 'outside_removed', 'line_index', 'line_len',
    'lines', 'label_lines', 'label_candidates', 'badge_candidates', 'free_matches',
    'unknown_chars', 'state_count', 'candidate_count', 'state_code', 'has_value', 'eligible_labels',
    'cache_hits', 'cache_misses'))
ERROR_RULES = (
    ('plusieurs états', 'STATE_MULTIPLE'), ('états contradictoires', 'STATE_CONFLICT'),
    ('état hors contexte', 'STATE_UNSAFE'),
    ('identité outlook', 'IDENTITY_DIFF'),
    ('métadonnées différentes', 'METADATA_DIFF'), ('date', 'DATE'),
    ('conteneur trop large', 'HTML_CONTAINER'), ('plusieurs changements', 'ASSIGN_MULTIPLE'),
    ('assigné non distinguable', 'ASSIGN_AMBIGUOUS'), ('état absent', 'STATE_MISSING'),
    ('état non reconnu', 'STATE_UNKNOWN'), ('état inconnu', 'STATE_UNKNOWN'),
    ('même date', 'EQUAL_DATES'), ('doublon', 'DUPLICATE'), ('filtre', 'FILTER'),
    ('dossier', 'FOLDER'), ('tableau', 'TABLE'), ('table', 'TABLE'),
    ('modifié', 'CHANGED'), ('changé', 'CHANGED'), ('corps inaccessible', 'CONTENT'))
PARSE_ERRORS = {
    'STATE_MISSING': 'État absent : aucun champ ni badge fiable, ticket ignoré',
    'STATE_UNKNOWN': 'État non reconnu : valeur ambiguë ou état inconnu',
    'STATE_MULTIPLE': 'Plusieurs états différents : ticket ignoré',
    'STATE_CONFLICT': 'États contradictoires entre Body et HTML : ticket ignoré',
    'STATE_UNSAFE': 'État hors contexte : ticket ignoré',
    'ASSIGN_AMBIGUOUS': 'Ancien/nouvel assigné non distinguable : ignoré',
    'ASSIGN_MULTIPLE': 'Plusieurs changements de personne assignée : ignoré',
}


def error_code(exc):
    # Le texte sert uniquement à classer ; il n'est jamais écrit dans un log.
    if isinstance(exc, ImportError):
        return 'DEPENDENCY'
    if isinstance(exc, OSError):
        return 'OS'
    if isinstance(getattr(exc, 'hresult', None), int):
        return 'COM'
    text = str(exc).casefold()
    return next((code for pattern, code in ERROR_RULES if pattern in text), 'OTHER')


class AnonymousDiagnostic:
    """Identifiants HMAC à clé éphémère ; aucune clé ni table de correspondance sauvegardée.
    Les champs et chaînes sont filtrés AVANT sérialisation. Erreurs COM sans texte.
    Un échec d'écriture interrompt le programme au lieu de perdre le diagnostic.
    """
    def __init__(self, directory=None):
        self.directory = Path(directory) if directory is not None else None
        self.key = secrets.token_bytes(32)
        self.started = time.monotonic()
        self.sequence = 0
        self.mode = None
        self.current = None
        self.handles = {}
        self.errors = 0
        self.analyses = 0

    def ref(self, kind, value):
        if not value:
            return None
        payload = json.dumps([kind, value], ensure_ascii=False, default=str).encode('utf-8')
        return kind + '_' + hmac.new(self.key, payload, hashlib.sha256).hexdigest()[:16]

    @staticmethod
    def safe_value(key, value):
        if value is None or type(value) in (bool, int):
            return value
        if type(value) is float:
            import math
            return value if math.isfinite(value) else None
        if isinstance(value, str):
            if key in ('mail', 'ticket'):
                return value if re.fullmatch(r'(?:mail|ticket)_[0-9a-f]{16}', value) else None
            if key == 'build':
                return value if re.fullmatch(r'[0-9a-f]{12}', value) else None
            return value if value in DIAG_ENUMS else None
        return None

    def emit(self, event, record=None, **fields):
        if self.directory is None:
            return
        self.sequence += 1
        row = {'seq': self.sequence, 'elapsed_s': round(time.monotonic() - self.started, 3),
               'event': event if event in DIAG_EVENTS else 'JOURNAL'}
        if self.mode in ('fermes', 'a_traiter'):
            row['mode'] = self.mode
        record = record if record is not None else self.current
        if record is not None:
            row['mail'] = self.ref('mail', record.uid)
            row['ticket'] = self.ref('ticket', record.ticket)
        for key, value in fields.items():
            if key in DIAG_FIELDS:
                row[key] = self.safe_value(key, value)
        line = json.dumps(row, ensure_ascii=True, allow_nan=False) + '\n'
        names = ['jira_diagnostic_anonyme.log']
        if self.mode in ('fermes', 'a_traiter'):
            names.append('jira_' + self.mode + '_anonyme.log')
        try:
            for name in names:
                if name not in self.handles:
                    self.handles[name] = (self.directory / name).open('w', encoding='utf-8')
                self.handles[name].write(line)
                if event in ('SESSION', 'PLAN', 'CONFIRM', 'SUMMARY', 'ERROR', 'WRITE', 'SCAN_END', 'REVALIDATE') or self.sequence % 128 == 0:
                    self.handles[name].flush()
        except OSError as exc:
            raise SafetyError('Écriture du diagnostic impossible ; analyse arrêtée') from exc

    def error(self, exc, stage='unknown', record=None):
        self.errors += 1
        chain = exc
        seen = set()
        while getattr(chain, '__cause__', None) is not None and id(chain) not in seen:
            seen.add(id(chain))
            chain = chain.__cause__
        com_code = None
        info = getattr(chain, 'excepinfo', None)
        if isinstance(info, tuple) and len(info) > 5 and type(info[5]) is int:
            com_code = info[5]
        self.emit('ERROR', record, stage=stage, code=error_code(exc),
                  hresult=getattr(chain, 'hresult', None), com_code=com_code)

    def flush(self):
        for handle in self.handles.values():
            handle.flush()

    def close(self):
        for handle in self.handles.values():
            handle.close()
        self.handles.clear()


DIAG = AnonymousDiagnostic()  # Désactivé pour imports et tests purs.


def raw_date_diagnostic(value, source, record=None, **fields):
    if isinstance(value, datetime):
        offset = value.utcoffset() if value.tzinfo else None
        DIAG.emit('RAW_DATE', record, source=source, aware=value.tzinfo is not None,
                  offset_s=offset.total_seconds() if offset is not None else None,
                  microsecond=value.microsecond, **fields)


class AnonymousJournal:
    def info(self, message, *args):
        # Ne formate JAMAIS message/args : ils peuvent contenir des données métier.
        DIAG.emit('JOURNAL', level='info')
    def warning(self, message, *args):
        DIAG.emit('JOURNAL', level='warning', code=error_code(message))
    def error(self, message, *args):
        exc = next((a for a in args if isinstance(a, BaseException)), None)
        if exc is not None:
            DIAG.error(exc, 'main')
        else:
            DIAG.emit('JOURNAL', level='error')
    exception = error


# --- Configuration ---------------------------------------------------------
@dataclass
class Config:
    user_name: str = 'Frédéric Chautems'
    jira_name: str = 'Jira'
    action_name: str = 'A traiter'
    entry_id: str = ''
    store_id: str = ''
    folder_path: str = ''

    @classmethod
    def load(cls, path):
        if not path.exists():
            return cls()
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            cfg = cls(**{k: v for k, v in data.items() if k in cls.__dataclass_fields__})
            if not all(isinstance(v, str) for v in vars(cfg).values()):
                raise ValueError('Les valeurs doivent être des chaînes')
            if not all(norm(v) for v in (cfg.user_name, cfg.jira_name, cfg.action_name)):
                raise ValueError('Nom utilisateur/dossier vide')
            if norm(cfg.jira_name) == norm(cfg.action_name):
                raise ValueError('Les deux dossiers doivent être distincts')
            return cfg
        except Exception as exc:
            raise SafetyError(f'Configuration invalide : {exc}') from exc

    def save(self, path):
        tmp = path.with_suffix('.tmp')
        tmp.write_text(json.dumps(vars(self), ensure_ascii=False, indent=2), encoding='utf-8')
        tmp.replace(path)


# --- Parsing Jira (pur, indépendant de COM) --------------------------------
STATES = {
    'en analyse': 'En analyse', 'en cours': 'En cours', 'en attente': 'En attente',
    'fermee': 'Fermée', 'ferme': 'Fermée', 'closed': 'Fermée', 'livree': 'Livrée', 'ouverte': 'Ouverte',
    'pour approbation': 'Pour approbation', 'pret pour dev': 'PRÊT POUR DEV',
    'refusee': 'Refusée', 'resolue': 'Résolue', 're-ouverte': 'Ré-ouverte',
    'reouverte': 'Ré-ouverte', 're ouverte': 'Ré-ouverte', 'verifiee': 'Vérifiée',
    'cours': 'En cours', 'attente': 'En attente',
    'ouvert': 'Ouverte', 'open': 'Ouverte',
    'reouvert': 'Ré-ouverte', 're-ouverte': 'Ré-ouverte', 're-opened': 'Ré-ouverte', 'reopened': 'Ré-ouverte',
    'resolu': 'Résolue', 'resolved': 'Résolue', 'livre': 'Livrée',
    'refuse': 'Refusée', 'rejete': 'Refusée', 'rejetee': 'Refusée', 'rejected': 'Refusée',
    'verifie': 'Vérifiée', 'verified': 'Vérifiée', 'in progress': 'En cours',
    'a faire': 'À faire', 'to do': 'À faire', 'todo': 'À faire',
    'waiting': 'En attente', 'pending': 'En attente',
    'termine': 'Terminée', 'terminee': 'Terminée', 'done': 'Terminée',
}
STATE_RE = re.compile(r'(?<!\w)(' + '|'.join(re.escape(s) for s in sorted(STATES, key=len, reverse=True)) + r')(?!\w)')
UPDATE_RE = re.compile(r'^(?:\d+\s+)?mises? a jour\s*:?$')
UPDATE_NOTICE_RE = re.compile(r'^there (?:is|are) \d+ updates?[.!:]?(?:\s+ce ticket vous a ete assigne[.!]?)?$')
COMMENT_RE = re.compile(r'^(?:\d+\s+)?(?:commentaires?|comments?)\s*:?$')
COMMENT_NOTICE_RE = re.compile(r'^there (?:is|are) \d+ comments?[.!:]?$')
STOP_RE = re.compile(r'^(?:details(?: du ticket)?|description|pieces jointes|attachments|historique|voir le ticket|voir dans jira|view issue|vous recevez.*|you are receiving.*|gerer les notifications.*|manage notifications.*)$')
AUTHOR_RE = re.compile(r'(?:ajoute|commente|added|commented)\s+(?:par|by)\b|^(?:auteur|author)\s*:|\ba (?:ajoute un commentaire|ecrit)\b|\b(?:added a comment|wrote)\b')
ASSIGN_RE = re.compile(r'^(?:personne assignee|assigned to|assign to|assignee)\b\s*:?\s*')
LABEL_STATE_RE = re.compile(r'^(?:etat|statut|status)\b\s*:?\s*')


@dataclass(frozen=True)
class Relevance:
    relevant: bool = False
    reason: str = ''


class JiraParser:
    def __init__(self, name):
        self.name = norm(name)
        if not self.name:
            raise SafetyError('Nom utilisateur vide')
        self.name_re = re.compile(r'(?<!\w)' + re.escape(self.name) + r'(?!\w)')

    @staticmethod
    def raw_soup(html):
        try:
            from bs4 import BeautifulSoup
        except ImportError as exc:
            raise SafetyError('Installer beautifulsoup4 : python -m pip install beautifulsoup4') from exc
        return BeautifulSoup(html or '', 'html.parser')

    @staticmethod
    def decoration_nodes(soup):
        """Cascade des décorations simples ; conflit CSS complexe = refus prudent.
        Les sélecteurs sont appliqués entiers, jamais décomposés en classes.
        """
        winners = {}
        order = 0

        def declarations(rules):
            for name, value in re.findall(r'([\w-]+)\s*:\s*([^;{}]+)', rules):
                if name.casefold() not in ('text-decoration', 'text-decoration-line'):
                    continue
                important = bool(re.search(r'!\s*important\s*$', value, re.I))
                value = re.sub(r'!\s*important\s*$', '', value, flags=re.I).strip().casefold()
                tokens = set(value.split())
                if tokens & {'line-through', 'none', 'underline', 'overline'}:
                    yield important, 'line-through' in tokens

        def specificity(selector):
            # Les pseudo-classes fonctionnelles ont des règles de priorité
            # propres : ne pas deviner leur poids lorsqu'elles se contredisent.
            if ':' in selector or '@' in selector or '\\' in selector:
                return None
            attrs = len(re.findall(r'\[[^]]*\]', selector))
            plain = re.sub(r'\[[^]]*\]', '', selector)
            ids = len(re.findall(r'#[\w-]+', plain))
            classes = len(re.findall(r'\.[\w-]+', plain)) + attrs
            plain = re.sub(r'[.#][\w-]+', '', plain)
            types = len(re.findall(r'(?<![\w-])[a-zA-Z_][\w-]*', plain))
            return ids, classes, types

        def accept(tag, selector, rank, value):
            previous = winners.get(id(tag))
            if previous is not None:
                old_rank, old_value, old_selector = previous
                if rank[:2] == old_rank[:2] and (rank[2] is None or old_rank[2] is None):
                    if selector != old_selector and value != old_value:
                        raise SafetyError('Styles de barré contradictoires : priorité CSS indéterminée')
                    # Même sélecteur : la dernière déclaration de même importance gagne.
                    if selector != old_selector:
                        return
                elif rank < old_rank:
                    return
            winners[id(tag)] = (rank, value, selector)

        for style_tag in soup.find_all('style'):
            css = re.sub(r'/\*.*?\*/', '', style_tag.get_text(), flags=re.S)
            for selectors, rules in re.findall(r'([^{}]+)\{([^{}]*)\}', css):
                for important, struck in declarations(rules):
                    order += 1
                    for selector in selectors.split(','):
                        selector = selector.strip()
                        try:
                            tags = soup.select(selector)
                        except Exception:
                            continue
                        for tag in tags:
                            accept(tag, selector, (important, False, specificity(selector), order), struck)
        for tag in soup.find_all(style=True):
            for important, struck in declarations(tag.get('style', '')):
                order += 1
                accept(tag, '<inline>', (important, True, (0, 0, 0), order), struck)
        return {node for node, (_, struck, _) in winners.items() if struck}

    @staticmethod
    def field_section(section, heading, node=None):
        if section in ('comments', 'stop') and heading == 'updates':
            # Une phrase de commentaire n'est pas un en-tête de section.
            title = node.find_parent(['h1', 'h2', 'h3', 'h4', 'h5', 'h6']) if node is not None else None
            in_comment = title is not None and any(
                any(re.search(r'(?:^|[-_])(?:comment|description)(?:$|[-_])', str(c), re.I)
                    for c in parent.get('class', [])) for parent in title.parents)
            if title is None or in_comment or title.find_parent(['blockquote', 'p', 'li']):
                return section
        return heading or section

    @staticmethod
    def clean_soup(soup):
        from bs4 import Comment
        for node in list(soup.find_all(string=lambda t: isinstance(t, Comment))):
            node.extract()
        # Body ne conserve pas la provenance d'une citation HTML. En présence
        # de citations, seul le HTML hors citation prouve l'état actuel.
        has_quotes = bool(soup.find('blockquote'))
        struck_nodes = JiraParser.decoration_nodes(soup)
        previous_states, section = set(), None
        for tag in list(soup.find_all(True)):
            if tag.parent is None:
                continue
            heading = None
            if tag.name in ('p', 'div', 'td', 'th', 'li', 'h1', 'h2', 'h3', 'h4') and not tag.find(['table', 'tr', 'p', 'div']):
                heading = JiraParser.heading(tag.get_text(' ', strip=True))
            if heading:
                section = JiraParser.field_section(section, heading, next(iter(tag.strings), None))
            classes = {str(c).casefold() for c in tag.get('class', [])}
            removed = any(c in ('diffremoved', 'diffdeleted', 'diffremovedchars', 'diffdeletedchars') or
                          re.search(r'(?:^|[-_])(?:removed|deleted|old)(?:$|[-_])', c) for c in classes)
            struck = (tag.name in ('del', 's', 'strike') or
                      removed or id(tag) in struck_nodes)
            if struck and section not in ('comments', 'stop') and not tag.find_parent('blockquote'):
                # Une ancienne valeur ne peut expliquer Body que si elle vient
                # d'un champ État local admissible, pas d'un commentaire libre.
                for parent in tag.parents:
                    if parent.name not in ('p', 'li', 'div', 'td', 'th', 'tr'):
                        continue
                    if parent.find(['table', 'tr']):
                        continue
                    lines = JiraParser.visible_lines(parent)
                    if lines and LABEL_STATE_RE.match(lines[0]):
                        try:
                            previous_states.add(JiraParser.state_value(tag.get_text(' ', strip=True)))
                        except SafetyError:
                            pass
                        break
            if struck or tag.name in ('script', 'style', 'blockquote'):
                tag.decompose()
        # Métadonnées en mémoire sur ce DOM ; aucun contenu privé dans le cache/log.
        soup.__dict__['_jira_previous_states'] = previous_states
        soup.__dict__['_jira_has_quotes'] = has_quotes
        return soup

    @staticmethod
    def visible_lines(block):
        """Conserver br/paragraphes/rangées, joindre les fragments inline."""
        from bs4 import NavigableString
        parts = []
        def visit(node):
            if isinstance(node, NavigableString):
                # Les noeuds inline sont contigus à l'écran ; leurs espaces
                # réels se trouvent dans le texte, pas entre les balises.
                parts.append(str(node))
                return
            boundary = getattr(node, 'name', '') in ('p', 'div', 'li', 'tr', 'br', 'hr', 'h1', 'h2', 'h3', 'h4')
            if boundary:
                parts.append('\n')
            for child in node.children:
                visit(child)
            if boundary:
                parts.append('\n')
        visit(block)
        lines = []
        for raw in ''.join(parts).splitlines():
            # Un autre champ explicite est aussi une limite, même si Outlook
            # affiche les spans sur deux lignes par CSS sans <br> dans le HTML.
            lines.extend(re.split(r'\s+(?=(?:etat|statut|status|personne assignee|assigned to|assign to|assignee)\b\s*:)', norm(raw)))
        return [line for line in lines if line]

    @classmethod
    def local_field_values(cls, block, label):
        cells = block.find_all(['td', 'th'], recursive=False) if block.name == 'tr' else []
        if len(cells) >= 2 and label.fullmatch(norm(cells[0].get_text('', strip=False))):
            return [norm(cells[-1].get_text('', strip=False))]
        lines = cls.visible_lines(block)
        values = []
        for index, line in enumerate(lines):
            if not label.match(line):
                continue
            value = label.sub('', line, count=1)
            if not value:
                following = []
                for next_line in lines[index + 1:index + 7]:
                    if cls.heading(next_line) or re.match(r'^[^:]{1,80}:', next_line) or ASSIGN_RE.match(next_line) or LABEL_STATE_RE.match(next_line):
                        break
                    following.append(next_line)
                value = ' '.join(following)
            values.append(value)
        return values

    @classmethod
    def soup(cls, html):
        return cls.clean_soup(cls.raw_soup(html))

    @staticmethod
    def heading(node):
        n = norm(node)
        if UPDATE_RE.fullmatch(n) or UPDATE_NOTICE_RE.fullmatch(n):
            return 'updates'
        if COMMENT_RE.fullmatch(n) or COMMENT_NOTICE_RE.fullmatch(n):
            return 'comments'
        if STOP_RE.fullmatch(n):
            return 'stop'
        return None

    def html_heading(self, text):
        direct = self.heading(text)
        if direct:
            return direct
        # Les templates Jira divisent « There is <strong>1 update.</strong> »
        # en plusieurs noeuds. Assemble seulement un petit bloc d'en-tête.
        block = text.find_parent(['p', 'div', 'td', 'li', 'h1', 'h2', 'h3', 'h4'])
        if block is not None:
            value = norm(block.get_text(' ', strip=True))
            if len(value) <= 180 and not block.find(['table', 'tr', 'p', 'div']):
                return self.heading(value)
        return None

    def assignment(self, html, parsed=None):
        if not html:
            return False
        soup = parsed if parsed is not None else self.soup(html)
        section = None
        values = []
        seen_rows = set()
        for text in soup.find_all(string=True):
            n = norm(text)
            h = self.html_heading(text)
            if h:
                section = self.field_section(section, h, text)
                continue
            if section in ('comments', 'stop'):
                continue
            label_cell = text.find_parent(['td', 'th', 'p', 'li', 'div'])
            local_label = label_cell.get_text('', strip=False) if label_cell else n
            if not ASSIGN_RE.match(n) and not ASSIGN_RE.match(norm(local_label)):
                continue
            # Remonter du champ vers ses parents, et non vers la table de mise
            # en page en priorité. Un grand ancêtre n'invalide pas un champ local.
            row, local_values = None, []
            for block in text.parents:
                if block.name not in ('p', 'li', 'div', 'td', 'th', 'tr'):
                    continue
                if block.find(['table', 'tr']) or any(self.heading(t) for t in block.stripped_strings):
                    continue
                candidates = self.local_field_values(block, ASSIGN_RE)
                if not candidates:
                    continue
                if not any(candidates) and block.name != 'tr':
                    continue  # Étiquette seule : essayer son parent immédiat.
                row, local_values = block, candidates
                break
            if row is None:
                if not self.name_re.search(norm(soup.get_text(' ', strip=True))):
                    continue  # Aucun nom correspondant dans les valeurs non barrées.
                # Champ explicite vu mais aucune valeur locale exploitable :
                # ce critère reste indécidable ; une mention peut suffire.
                raise SafetyError('Ancien/nouvel assigné non distinguable : champ local absent')
            if id(row) in seen_rows:
                continue
            seen_rows.add(id(row))
            for value in local_values:
                value = re.split(r'\s*(?:->|→|=>)\s*', norm(value))[-1]
                # Normaliser chaque copie avant de dédupliquer (nom + lien mail).
                value = re.sub(r'\s*[<(][^<>]*[>)]\s*$', '', value).strip()
                values.append(value)
        values = list(dict.fromkeys(values))
        if len(values) > 1:
            if not any(self.name_re.search(v) for v in values):
                DIAG.emit('ASSIGNMENT', rows_found=len(values), matches=False)
                return False
            raise SafetyError('Plusieurs changements de personne assignée : ignoré')
        if not values:
            DIAG.emit('ASSIGNMENT', rows_found=0, matches=False)
            return False
        # Égalité du nom, jamais simple substring ; lien mail facultatif.
        value = re.sub(r'\s*[<(][^<>]*[>)]\s*$', '', values[0]).strip()
        if self.name_re.search(value) and value != self.name:
            raise SafetyError('Ancien/nouvel assigné non distinguable : ignoré')
        DIAG.emit('ASSIGNMENT', rows_found=len(values), matches=value == self.name)
        return value == self.name

    def assignment_text(self, body):
        """Texte seul : champ explicite inline ou transition avec séparateur."""
        section, values = None, []
        for line in str(body or '').splitlines():
            value = norm(line)
            heading = self.heading(value)
            if heading:
                section = self.field_section(section, heading)
                continue
            if section in ('comments', 'stop') or not ASSIGN_RE.match(value):
                continue
            value = ASSIGN_RE.sub('', value, count=1)
            if not value:
                raise SafetyError('Ancien/nouvel assigné non distinguable en texte seul')
            value = re.split(r'\s*(?:->|→|=>)\s*', value)[-1]
            value = re.sub(r'\s*[<(][^<>]*[>)]\s*$', '', value).strip()
            values.append(value)
        values = list(dict.fromkeys(values))
        if len(values) > 1:
            if not any(self.name_re.search(v) for v in values):
                DIAG.emit('ASSIGNMENT', source='body', rows_found=len(values), matches=False)
                return False
            raise SafetyError('Plusieurs changements de personne assignée : ignoré')
        if not values:
            DIAG.emit('ASSIGNMENT', source='body', rows_found=0, matches=False)
            return False
        if self.name_re.search(values[0]) and values[0] != self.name:
            raise SafetyError('Ancien/nouvel assigné non distinguable : ignoré')
        DIAG.emit('ASSIGNMENT', source='body', rows_found=1, matches=values[0] == self.name)
        return values[0] == self.name

    def comment_mention(self, text):
        """Mode prudent : section délimitée, métadonnées exclues, nom seul ignoré."""
        section = None
        after_author = False
        for line in str(text or '').splitlines():
            n = norm(line)
            if not n:
                continue
            h = self.heading(n)
            if h:
                section = h
                after_author = False
                continue
            if section != 'comments':
                continue
            if AUTHOR_RE.search(n):
                after_author = True
                continue
            if after_author and (n == self.name or re.fullmatch(r'\d[\d\s./:\-]*(?:a \d.*)?', n)):
                continue
            after_author = False
            # Un nom isolé peut être l'auteur. Une vraie citation a du contenu ou @.
            if n == self.name:
                continue
            if re.match(re.escape(self.name) + r'\s+(?:le\s+\d|on\s+(?:\d|[a-z]+\s+\d)|yesterday\b|today\b|\d+\s+(?:minutes?|hours?|days?)\s+ago\b|il y a\b|hier\b|aujourd.hui\b|\d[\d/.:\- ]*(?:$|a\s+\d))', n):
                continue  # Auteur suivi d'une date, même sans « Ajouté par ».
            if self.name_re.search(n):
                return True
        return False

    def prepare(self, html):
        parsed = self.raw_soup(html) if html else None
        before = None
        if parsed is not None and DIAG.directory is not None:
            before = dict(name_in_html=bool(self.name_re.search(norm(parsed.get_text(' ', strip=True)))),
                          struck_tags=sum(t.name in ('s','strike','del') or 'line-through' in norm(t.get('style','')) for t in parsed.find_all(True)),
                          author_markers=sum(bool(AUTHOR_RE.search(norm(t))) for t in parsed.find_all(string=True)))
        if parsed is not None:
            self.clean_soup(parsed)
        return parsed, before

    def relevance(self, html, body, parsed=None, before=None):
        if parsed is None and html:
            parsed, before = self.prepare(html)
        self.probe(html, body, parsed, before)
        assignment_error = None
        try:
            assigned = self.assignment(html, parsed) if html else self.assignment_text(body)
            if assigned:
                return Relevance(True, 'Nouvel assigné')
        except SafetyError as exc:
            assignment_error = exc
            DIAG.error(exc, 'assignment')
        # Deux critères indépendants : une assignation ambiguë ne masque pas
        # une vraie mention. Body n'est pas un repli d'assignation en HTML :
        # il perd la distinction des anciennes valeurs barrées.
        text = self.comment_text(html, parsed) if html else body
        mentioned = self.comment_mention(text)
        DIAG.emit('MENTION', matches=mentioned)
        if mentioned:
            return Relevance(True, 'Mention dans commentaire')
        if assignment_error is not None:
            raise assignment_error
        return Relevance()

    def probe(self, html, body, parsed=None, before=None):
        if DIAG.directory is None:
            return
        clean_text = parsed.get_text(' ', strip=True) if parsed is not None else ''
        headings = [self.html_heading(t) for t in parsed.find_all(string=True)] if parsed is not None else []
        before = before or dict(name_in_html=False, struck_tags=0, author_markers=0)
        DIAG.emit('PARSER_INPUT', has_html=bool(html), has_body=bool(body),
                  html_len=len(html or ''), body_len=len(body or ''),
                  name_in_html=before['name_in_html'],
                  name_in_body=bool(self.name_re.search(norm(body))),
                  name_after_strike=bool(self.name_re.search(norm(clean_text))),
                  assignment_labels=len(re.findall(r'personne assignee|assigned to|assign to|assignee', norm(clean_text))),
                  comment_headings=headings.count('comments'), update_headings=headings.count('updates'),
                  struck_tags=before['struck_tags'], author_markers=before['author_markers'])

    def comment_text(self, html, parsed=None):
        soup = parsed if parsed is not None else self.soup(html)
        # En-têtes d'auteur : supprime le bloc local entier, y compris son lien.
        for tag in list(soup.find_all(True)):
            if tag.parent is None:
                continue
            classes = ' '.join(tag.get('class', []))
            if re.search(r'(?:^|[\s_-])(?:author|metadata|avatar)(?:$|[\s_-])', classes, re.I):
                tag.decompose()
        for node in list(soup.find_all(string=True)):
            if getattr(node, 'parent', None) is None or not AUTHOR_RE.search(norm(node)):
                continue
            block = node.find_parent(['p', 'tr', 'li']) or node.find_parent('div')
            if block and not block.find(['p', 'tr', 'li', 'div', 'table']):
                cell = node.find_parent(['td', 'th']) if block.name == 'tr' else None
                if cell is not None and len(block.find_all(['td', 'th'], recursive=False)) > 1:
                    cell.decompose()  # Un commentaire peut être dans la cellule suivante.
                    continue
                children = list(block.children)
                top = node
                while top.parent is not block and top.parent is not None:
                    top = top.parent
                if top in children:
                    br = next((c for c in children[children.index(top) + 1:]
                               if getattr(c, 'name', None) == 'br'), None)
                    if br is not None:
                        for child in children[:children.index(br) + 1]:
                            child.extract()
                        continue
                block.decompose()
        # Préserve les limites des paragraphes mais joint les liens inline au
        # texte : « Bonjour <a>Frédéric Chautems</a>, ... » est une vraie mention.
        from bs4 import NavigableString
        parts = []
        def visit(node):
            if isinstance(node, NavigableString):
                parts.append(str(node))
                return
            if node.name == 'a' and ('mention' in {str(c).casefold() for c in node.get('class', [])}
                                     or node.has_attr('data-mention')):
                # Le lien typé comme mention distingue un nom isolé de l'auteur.
                parts.append('@')
            block = getattr(node, 'name', '') in ('p', 'div', 'tr', 'li', 'h1', 'h2', 'h3', 'h4', 'br', 'hr')
            if block:
                parts.append('\n')
            for child in node.children:
                visit(child)
            if block:
                parts.append('\n')
        visit(soup)
        return ''.join(parts)

    @staticmethod
    def state_code(value):
        return {'Fermée': 'closed', 'Ouverte': 'open_state', 'Ré-ouverte': 'reopened_state',
                'Résolue': 'resolved_state', 'Livrée': 'delivered_state', 'Refusée': 'rejected_state',
                'Vérifiée': 'verified_state', 'En cours': 'progress_state', 'En analyse': 'analysis_state',
                'En attente': 'waiting_state', 'Pour approbation': 'approval_state',
                'PRÊT POUR DEV': 'ready_state', 'Terminée': 'done_state', 'À faire': 'todo_state'}.get(value, 'unknown_state')

    @staticmethod
    def state_value(text):
        value = norm(text)
        matches = list(STATE_RE.finditer(value))
        # Seulement états et séparateurs. Un état inconnu ne devient jamais Fermée.
        residue = STATE_RE.sub('', value).strip(' \t:→>-=»[]()')
        if not matches or residue:
            raise SafetyError('État non reconnu : valeur ambiguë ou état inconnu')
        return STATES[matches[-1].group(1)]

    def state(self, html, body, parsed=None):
        """Champ local État, puis badge isolé du début (jamais texte libre).
        Les anciens/nouveaux états répartis en cellules ou lignes sont réunis.
        Plusieurs représentations identiques ne sont pas une ambiguïté.
        """
        candidates = {'html': [], 'body': []}
        lines_by_source = {'body': str(body or '').splitlines()}
        soup = parsed if parsed is not None else (self.soup(html) if html else None)
        field_nodes = set()
        if soup is not None:
            if soup.__dict__.get('_jira_has_quotes', False):
                lines_by_source['body'] = []
            html_nodes = []
            seen_blocks = set()
            for node in soup.strings:
                block = node.find_parent(['p', 'li', 'div', 'td', 'th', 'h1', 'h2', 'h3', 'h4'])
                if block is not None and not block.find(['table', 'tr', 'p', 'div']):
                    if id(block) in seen_blocks:
                        continue
                    seen_blocks.add(id(block))
                    raw_lines = self.visible_lines(block)
                else:
                    raw_lines = str(node).splitlines()
                html_nodes.extend((node, line) for line in raw_lines if norm(line))
            lines_by_source['html'] = [line for _, line in html_nodes]
            seen = set()
            section = None
            for node in soup.find_all(string=True):
                heading = self.html_heading(node)
                if heading:
                    section = self.field_section(section, heading, node)
                    continue
                if section in ('comments', 'stop'):
                    continue
                cell = node.find_parent(['td', 'th'])
                local = norm(cell.get_text(' ', strip=True)) if cell else norm(node)
                if cell is not None and not LABEL_STATE_RE.match(local):
                    local = norm(cell.get_text('', strip=True))
                if not LABEL_STATE_RE.match(local):
                    block = node.find_parent(['p', 'li', 'div'])
                    if block is None or block.find(['table', 'tr', 'p', 'div']):
                        continue
                    local = norm(block.get_text('', strip=False))
                    if not LABEL_STATE_RE.match(local):
                        continue
                row, local_values = None, []
                for block in node.parents:
                    if block.name not in ('p', 'li', 'div', 'td', 'th', 'tr'):
                        continue
                    if block.find(['table', 'tr']) or any(self.heading(t) for t in block.stripped_strings):
                        continue
                    values = self.local_field_values(block, LABEL_STATE_RE)
                    if not values or (not any(values) and block.name != 'tr'):
                        continue
                    row, local_values = block, values
                    break
                if row is None or id(row) in seen:
                    continue
                seen.add(id(row))
                candidates['html'].extend(local_values)
                field_nodes.update(id(n) for n in row.find_all(string=True))
        for source, raw_lines in lines_by_source.items():
            lines = [norm(x) for x in raw_lines if norm(x)]
            labels, eligible_labels, badges, free = 0, 0, [], 0
            stopped, badge_header = False, True
            consumed = set()
            for index, line in enumerate(lines):
                heading = self.heading(line)
                if heading in ('comments', 'stop'):
                    badge_header = False
                if heading in ('comments', 'stop'):
                    stopped = True
                elif heading == 'updates' and source == 'html' and stopped:
                    stopped = self.field_section('comments', heading, html_nodes[index][0]) != 'updates'
                matches = list(STATE_RE.finditer(line))
                if matches:
                    free += 1
                    residue = STATE_RE.sub('', line).strip(' \t:→>-=»[]()')
                    DIAG.emit('STATE_CANDIDATE', source=source, stage='free', line_index=index + 1,
                              line_len=len(line), unknown_chars=len(residue), state_count=len(matches),
                              state_code=self.state_code(STATES[matches[-1].group(1)]), valid=False)
                label = LABEL_STATE_RE.match(line)
                if label:
                    labels += 1
                    if not stopped:
                        eligible_labels += 1
                    value = LABEL_STATE_RE.sub('', line, count=1)
                    # HTML déjà associé à une cellule : pas d'autre extraction ligne par ligne.
                    if not stopped and (source == 'body' or not candidates['html']):
                        if not value:
                            following = []
                            for next_index in range(index + 1, min(index + 7, len(lines))):
                                next_line = lines[next_index]
                                if LABEL_STATE_RE.match(next_line) or self.heading(next_line):
                                    break
                                try:
                                    self.state_value(next_line)
                                except SafetyError:
                                    # Une première valeur inconnue est une vraie ambiguïté.
                                    if not following or ':' not in next_line:
                                        following.append(next_line)
                                    break
                                following.append(next_line)
                                consumed.add(next_index)
                            value = ' '.join(following)
                        if source == 'html':
                            try:
                                self.state_value(value)
                            except SafetyError:
                                DIAG.emit('STATE_CANDIDATE', source=source, stage='label', valid=False,
                                          line_len=len(value), unknown_chars=len(STATE_RE.sub('', value)),
                                          state_count=len(list(STATE_RE.finditer(value))), state_code='unknown_state')
                                continue  # Conteneur global non exploitable ; Body peut fournir un champ local.
                        candidates[source].append(value)
                elif (index < 40 and badge_header and not stopped and index not in consumed and matches
                      and (source != 'html' or id(html_nodes[index][0]) not in field_nodes)):
                    try:
                        self.state_value(line)
                    except SafetyError:
                        continue
                    badges.append(line)
            if eligible_labels and not candidates[source]:
                badges = []  # Un champ inconnu n'autorise pas son ancienne valeur comme badge.
            # Le journal ne contient que des comptes et des codes publics, aucun fragment de texte.
            DIAG.emit('STATE_PROBE', source=source, has_html=bool(html), has_body=bool(body),
                      lines=len(lines), label_lines=labels, eligible_labels=eligible_labels, label_candidates=len(candidates[source]),
                      badge_candidates=len(badges), free_matches=free)
            for kind, values in (('label', candidates[source]), ('badge', badges)):
                for value in values:
                    matches = list(STATE_RE.finditer(value))
                    residue = STATE_RE.sub('', value).strip(' \t:→>-=»[]()')
                    state = STATES[matches[-1].group(1)] if matches and not residue else None
                    DIAG.emit('STATE_CANDIDATE', source=source, stage=kind, has_value=bool(value),
                              line_len=len(value), unknown_chars=len(residue), state_count=len(matches),
                              state_code=self.state_code(state), valid=state is not None)
            lines_by_source[source] = (candidates[source], badges)
        # Un champ HTML local expose la nouvelle cellule et retire les valeurs barrées.
        # Sinon Body, comme V4 ; les HTML globaux ne masquent plus un champ Body valide.
        badges = lines_by_source.get('html', ([], []))[1] + lines_by_source['body'][1]
        for source in ('html', 'body'):
            values = candidates[source]
            if values:
                states = {self.state_value(value) for value in values}
                if len(states) != 1:
                    raise SafetyError('Plusieurs états différents : ticket ignoré')
                result = states.pop()
                if source == 'html' and candidates['body']:
                    try:
                        body_states = {self.state_value(value) for value in candidates['body']}
                    except SafetyError:
                        body_states = set()  # Cellule HTML nouvelle explicite, Body sans séparation fiable.
                    previous = soup.__dict__.get('_jira_previous_states', set()) if soup is not None else set()
                    explained = result in body_states and body_states - {result} <= previous
                    if body_states and body_states != {result} and not explained:
                        raise SafetyError('États contradictoires entre Body et HTML : ticket ignoré')
                if any(self.state_value(badge) != result for badge in badges):
                    raise SafetyError('États contradictoires entre badge et champ : ticket ignoré')
                DIAG.emit('STATE', source=source, stage='label', state_code=self.state_code(result))
                return result
        if badges:
            states = {self.state_value(value) for value in badges}
            if len(states) != 1:
                raise SafetyError('Plusieurs états différents dans le début du mail : ticket ignoré')
            result = states.pop()
            DIAG.emit('STATE', stage='badge', state_code=self.state_code(result))
            return result
        DIAG.emit('STATE', result='missing')
        raise SafetyError('État absent : aucun champ ni badge fiable, ticket ignoré')


# --- Modèle et plans purs --------------------------------------------------
@dataclass(frozen=True)
class Mail:
    entry_id: str
    store_id: str
    folder_id: str
    subject: str
    received: datetime
    unread: bool
    html: str = ''
    body: str = ''
    content_loaded: bool = False
    relevance: Relevance | None = field(default=None, compare=False)
    parsed_state: str | None = field(default=None, compare=False)
    revision: str | None = field(default=None, compare=False)
    parse_error: str | None = field(default=None, compare=False)
    content_complete: bool = field(default=True, compare=False)

    @property
    def ticket(self):
        return ticket_of(self.subject)

    @property
    def uid(self):
        return self.store_id, self.entry_id


@dataclass
class RejectedMail:
    mode: str
    record: Mail
    code: str
    detail: str


def rejection(record, mode, exc):
    code = 'EQUAL_DATES' if 'même date' in str(exc).casefold() else error_code(exc)
    return RejectedMail(mode, record, code, str(exc))


def remember_rejection(access, record, mode, exc):
    if not hasattr(access, 'rejections'):
        access.rejections = {}
    access.rejections.setdefault(mode, {})[record.uid] = rejection(record, mode, exc)


def group(mails):
    result = defaultdict(list)
    for mail in mails:
        if mail.ticket:
            result[mail.ticket].append(mail)
    return result


def latest(records):
    records = sorted(records, key=lambda m: m.received, reverse=True)
    if len(records) > 1 and records[0].received == records[1].received:
        raise SafetyError('Deux derniers mails ont la même date : ordre indéterminé')
    return records[0]


@dataclass
class TicketPlan:
    ticket: str
    mark: list[Mail] = field(default_factory=list)
    back: list[Mail] = field(default_factory=list)
    incoming: Mail | None = None
    reason: str = ''
    check: list[Mail] = field(default_factory=list)

    @property
    def active(self):
        return bool(self.mark or self.back or self.incoming)


@dataclass
class Plan:
    mode: str
    tickets: list[TicketPlan] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    rejections: list[RejectedMail] = field(default_factory=list)

    @property
    def active(self):
        return any(t.active for t in self.tickets)


class ClosedPlanner:
    @staticmethod
    def build(jira, action, parser):
        plan = Plan('fermes')
        # A traiter : seuls les numéros servent à l'exclusion. Jamais son corps/état.
        excluded = {key for m in action for key in mail_keys(m)}
        for key, records in sorted(group(jira).items()):
            if key in excluded or not any(m.unread for m in records):
                continue
            try:
                last = latest(records)
                DIAG.current = last
                if last.parse_error:
                    raise SafetyError(PARSE_ERRORS[last.parse_error])
                state = last.parsed_state or parser.state(last.html, last.body)
                DIAG.emit('STATE', last, result='closed' if state == 'Fermée' else 'other_state')
                if state == 'Fermée':
                    plan.tickets.append(TicketPlan(key, mark=[m for m in records if m.unread], reason='Dernier état : Fermée', check=[last]))
            except (SafetyError, TypeError) as exc:
                DIAG.error(exc, 'state')
                plan.warnings.append(f'{key} : {exc}')
                for record in sorted(records, key=lambda m: m.received, reverse=True):
                    if record.received == max(m.received for m in records):
                        plan.rejections.append(rejection(record, 'fermes', exc))
        return plan


class ActionPlanner:
    @staticmethod
    def build(jira, action, parser):
        plan = Plan('a_traiter')
        jg, ag = group(jira), group(action)
        for key in sorted(set(jg) | set(ag)):
            try:
                existing = ag.get(key, [])
                current = latest(existing) if existing else None
                # Vérifie les doublons avant d'en choisir un arbitrairement.
                if len(existing) > 1 and not (current.relevance or parser.relevance(current.html, current.body)).relevant:
                    raise SafetyError('Dernier doublon A traiter non pertinent : contrôle manuel requis')
                candidates = []
                for m in sorted(jg.get(key, []), key=lambda m: m.received, reverse=True):
                    if not m.unread:
                        continue
                    if current and m.received <= current.received:
                        continue
                    if candidates and m.received < candidates[0].received:
                        break
                    if not m.content_loaded and m.relevance is None:
                        continue
                    DIAG.current = m
                    if (m.relevance or parser.relevance(m.html, m.body)).relevant:
                        candidates.append(m)
                incoming = latest(candidates) if candidates else None
                # Propage uniquement depuis la tâche lue AU DÉBUT de l'analyse.
                # Ne propage jamais depuis le nouveau mail (même s'il est lu).
                mark = [m for m in jg.get(key, []) if current and not current.unread and m.unread and m.received < current.received]
                back = [m for m in existing if incoming or m.uid != current.uid]
                # La conservation de UnRead lors du retour a priorité sur la propagation.
                tp = TicketPlan(key, mark, back, incoming, 'Dernier mail pertinent' if incoming else 'Tâche lue / doublons')
                tp.check = ([current] if current else []) + [
                    m for m in jg.get(key, [])
                    if m.unread and (m.content_loaded or m.relevance is not None)
                    and (not current or m.received > current.received)
                    and (not incoming or m.received >= incoming.received)]
                if tp.active:
                    plan.tickets.append(tp)
            except (SafetyError, TypeError) as exc:
                plan.warnings.append(f'{key} : {exc}')
                records = ag.get(key, []) + jg.get(key, [])
                for record in records:
                    if record.received == max(m.received for m in records):
                        plan.rejections.append(rejection(record, 'a_traiter', exc))
        return plan


# --- Accès Outlook ---------------------------------------------------------
class ParsedMailCache:
    """Cache local des résultats, sans objet, nom, corps ni identifiant brut."""
    def __init__(self, path, user_name):
        build = PARSER_BUILD
        self.profile = hashlib.sha256((build + norm(user_name)).encode()).hexdigest()
        self.db = None
        self.pending = 0
        self.hits = self.misses = 0
        try:
            self.db = sqlite3.connect(path)
            self.db.execute('CREATE TABLE IF NOT EXISTS parsed (key TEXT, mode TEXT, revision TEXT, payload TEXT, PRIMARY KEY(key, mode))')
            self.db.commit()
        except (sqlite3.Error, OSError) as exc:
            DIAG.error(exc, 'cache')
            self.close()
        atexit.register(self.close)

    def key(self, record):
        return hashlib.sha256(json.dumps((self.profile, record.uid)).encode()).hexdigest()

    def get(self, record, mode, revision):
        if self.db is None or revision is None:
            self.misses += 1
            DIAG.emit('CACHE', record, result='disabled')
            return None
        try:
            row = self.db.execute('SELECT revision,payload FROM parsed WHERE key=? AND mode=?', (self.key(record), mode)).fetchone()
            payload = json.loads(row[1]) if row and row[0] == revision else None
            if payload is not None:
                valid = (isinstance(payload, dict) and
                         ((mode == 'fermes' and set(payload) == {'state'} and payload['state'] in set(STATES.values())) or
                          (mode == 'a_traiter' and set(payload) == {'relevant', 'reason'} and type(payload['relevant']) is bool and
                           payload['reason'] in ('', 'Nouvel assigné', 'Mention dans commentaire') and
                           payload['relevant'] == bool(payload['reason'])) or
                          (set(payload) == {'error'} and payload['error'] in PARSE_ERRORS and
                           ((mode == 'fermes' and payload['error'].startswith('STATE_')) or
                            (mode == 'a_traiter' and payload['error'].startswith('ASSIGN_'))))))
                if not valid:
                    payload = None
            if payload is not None:
                self.hits += 1
                DIAG.emit('CACHE', record, result='hit')
                return payload
        except (sqlite3.Error, ValueError, TypeError) as exc:
            DIAG.error(exc, 'cache')
        self.misses += 1
        DIAG.emit('CACHE', record, result='miss')
        return None

    def put(self, record, mode, revision, payload):
        if self.db is None or revision is None:
            return
        try:
            self.db.execute('INSERT OR REPLACE INTO parsed VALUES (?,?,?,?)',
                            (self.key(record), mode, revision, json.dumps(payload)))
            self.pending += 1
            if self.pending >= 32:
                self.flush()
        except sqlite3.Error as exc:
            DIAG.error(exc, 'cache')

    def flush(self):
        if self.db is not None:
            try:
                self.db.commit()
                self.pending = 0
            except sqlite3.Error as exc:
                DIAG.error(exc, 'cache')

    def close(self):
        if self.db is not None:
            self.flush()
            self.db.close()
            self.db = None


class OutlookAccess:
    def __init__(self, cfg, config_path):
        try:
            import win32com.client
            self.ns = win32com.client.Dispatch('Outlook.Application').GetNamespace('MAPI')
        except ImportError as exc:
            raise SafetyError('Installer pywin32 : python -m pip install pywin32') from exc
        except Exception as exc:
            raise SafetyError(f'Connexion Outlook impossible : {exc}') from exc
        self.cfg = cfg
        self.parser = JiraParser(cfg.user_name)
        self.cache = ParsedMailCache(BASE / 'jira_outlook_cache.sqlite', cfg.user_name)
        self.jira = self.resolve_jira(config_path)
        matches = [f for f in self.children(self.jira) if norm(f.Name) == norm(cfg.action_name)]
        if len(matches) != 1:
            raise SafetyError(f'Sous-dossier {cfg.action_name!r} absent ou ambigu sous Jira')
        self.action = matches[0]
        if str(self.action.StoreID) != str(self.jira.StoreID):
            raise SafetyError('Les deux dossiers doivent appartenir au même magasin Outlook')

    @staticmethod
    def children(folder):
        return [folder.Folders.Item(i) for i in range(1, folder.Folders.Count + 1)]

    def resolve_jira(self, path):
        cfg = self.cfg
        DIAG.emit('CACHE', present=bool(cfg.entry_id and cfg.store_id))
        if cfg.entry_id and cfg.store_id:
            try:
                cached = self.ns.GetFolderFromID(cfg.entry_id, cfg.store_id)
                if norm(cached.Name) == norm(cfg.jira_name):
                    DIAG.emit('CACHE', valid=True)
                    return cached
            except Exception:
                print('Cache Outlook invalide ; nouvelle sélection du dossier.')
        DIAG.emit('CACHE', valid=False)
        found, errors, visited = [], [], set()

        def visit(folder):
            try:
                uid = str(folder.StoreID), str(folder.EntryID)
                if uid in visited:
                    return
                visited.add(uid)
                if norm(folder.Name) == norm(cfg.jira_name):
                    found.append(folder)
                for child in self.children(folder):
                    visit(child)
            except Exception as exc:
                errors.append(str(exc))

        for i in range(1, self.ns.Folders.Count + 1):
            visit(self.ns.Folders.Item(i))
        if errors:
            raise SafetyError('Recherche de dossier incomplète ; aucun choix automatique : ' + errors[0])
        if not found:
            raise SafetyError(f'Dossier {cfg.jira_name!r} absent')
        if len(found) > 1:
            print('Plusieurs dossiers Jira :')
            for i, f in enumerate(found, 1):
                print(f'{i} - {f.FolderPath}')
            choice = input('Numéro du dossier voulu (Entrée pour annuler) : ')
            if not choice.isdigit() or not 1 <= int(choice) <= len(found):
                raise SafetyError('Sélection annulée')
            folder = found[int(choice) - 1]
        else:
            folder = found[0]
        cfg.entry_id, cfg.store_id, cfg.folder_path = str(folder.EntryID), str(folder.StoreID), str(folder.FolderPath)
        cfg.save(path)
        return folder

    @staticmethod
    def record(item, contents=False):
        def read(obj, attr, stage):
            try:
                value = getattr(obj, attr)
                DIAG.emit('PROPERTY', stage=stage, valid=True)
                return value
            except Exception as exc:
                DIAG.error(exc, stage)
                raise
        parent = read(item, 'Parent', 'parent')
        raw_received = read(item, 'ReceivedTime', 'receivedtime')
        entry = str(read(item, 'EntryID', 'entry_id'))
        store = str(read(parent, 'StoreID', 'store_id'))
        folder = str(read(parent, 'EntryID', 'folder_id'))
        subject = str(read(item, 'Subject', 'subject') or '')
        unread = bool(read(item, 'UnRead', 'unread'))
        html, body = '', ''
        complete = True
        if contents:
            # Comme V4 : lecture des propriétés intégrées, aucune PropertyAccessor.
            # Les deux représentations sont indépendantes ; aucune erreur cachée.
            errors = []
            available = 0
            for attr, stage in (('Body', 'body'), ('HTMLBody', 'htmlbody')):
                try:
                    value = str(read(item, attr, stage) or '')
                    available += 1
                    if attr == 'Body':
                        body = value
                    else:
                        html = value
                except Exception as exc:
                    errors.append(exc)
            complete = not errors
            if not available:
                raise SafetyError('Corps texte et HTML inaccessibles') from errors[0]
        result = Mail(entry, store, folder, subject, outlook_local(raw_received), unread,
                      html, body, contents, content_complete=complete)
        raw_date_diagnostic(raw_received, 'item', result)
        return result

    @staticmethod
    def table_rows(array):
        """Accepte les deux représentations SAFEARRAY sans deviner les colonnes."""
        if array is None or len(array) == 0:
            return []
        rows = [tuple(row) for row in array]
        def valid(records):
            return all(len(r) == 5 and isinstance(r[0], str) and isinstance(r[1], str)
                       and isinstance(r[2], datetime) and isinstance(r[3], (bool, int))
                       and isinstance(r[4], str) for r in records)
        if valid(rows):
            return rows
        if len(rows) == 5 and len({len(c) for c in rows}) == 1:
            transposed = list(zip(*rows))
            if valid(transposed):
                return transposed
        raise SafetyError('Format de tableau Outlook inattendu ; aucune opération appliquée')

    def scan(self, folder, filter_text='', retry=False):
        """Métadonnées en lots COM, sans ouvrir chaque MailItem ni son corps."""
        print(f'Lecture des en-têtes : {folder.Name}...', flush=True)
        result = []
        role = 'jira' if str(folder.EntryID) == str(self.jira.EntryID) else 'action'
        kind = 'unread' if filter_text == UNREAD_FILTER else ('targeted' if filter_text else 'all')
        DIAG.emit('SCAN_START', role=role, filter=kind)
        folder_id, store_id = str(folder.EntryID), str(folder.StoreID)
        try:
            table = folder.GetTable(filter_text, 0)
            table.Columns.RemoveAll()
            # UnRead est une propriété calculée non supportée comme colonne.
            # PR_MESSAGE_FLAGS est exposée en MAPI ; bit 0 = mail lu.
            for column in ('EntryID', 'Subject', 'ReceivedTime', MESSAGE_FLAGS, 'MessageClass'):
                table.Columns.Add(column)
            def estimated_count():
                try:
                    return int(table.GetRowCount())
                except Exception as exc:
                    DIAG.error(exc, 'table_count')
                    return None
            initial_count = estimated_count()
            print(f'  En-têtes estimés : {initial_count if initial_count is not None else "indisponible"}', flush=True)
            seen = 0
            while not table.EndOfTable:
                try:
                    rows = self.table_rows(table.GetArray(256))
                except Exception as exc:
                    DIAG.error(exc, 'table_array')
                    raise
                if not rows:
                    if table.EndOfTable:
                        break
                    raise SafetyError('Lecture du tableau interrompue')
                for entry_id, subject, received, flags, message_class in rows:
                    seen += 1
                    if message_class == 'IPM.Note' or message_class.startswith('IPM.Note.'):
                        # Outlook peut tronquer Subject dans sa table à 255 caractères.
                        if max(len(subject), len(subject.encode('utf-8')), len(subject.encode('utf-16-le'))) >= 254:
                            subject = str(self.ns.GetItemFromID(entry_id, store_id).Subject or '')
                        record = Mail(entry_id, store_id, folder_id, subject, outlook_local(received), not bool(flags & 1))
                        result.append(record)
                        DIAG.emit('SCAN_ROW', record, role=role, unread=record.unread,
                                  subject_len=len(subject), ticket_count=len(ticket_keys(subject)))
                        raw_date_diagnostic(received, 'table', record)
                print(f'  {seen} en-tête(s) lus', flush=True)
            final_count = estimated_count()
            DIAG.emit('SCAN_END', role=role, rows=seen, count=len(result),
                      initial_count=initial_count, final_count=final_count, ended=True,
                      count_exact=initial_count == final_count == seen)
            if len({m.uid for m in result}) != len(result):
                raise SafetyError('Doublon de lecture ; relancer une analyse')
            if not retry and initial_count is not None and final_count is not None and not initial_count == final_count == seen:
                # Le compte est une estimation, jamais une preuve de changement.
                # Une seule reprise d'en-têtes permet de récupérer une table
                # transitoire sans ouvrir tous les corps une seconde fois.
                DIAG.emit('REVALIDATE', stage='table', result='retry', rows=seen)
                return self.scan(folder, filter_text, retry=True)
        except Exception as exc:
            DIAG.error(exc, 'table')
            raise SafetyError(f'Lecture rapide impossible dans {folder.Name} : {exc}') from exc
        return sorted(result, key=lambda m: m.uid)

    def closed_metadata(self, keys=None):
        """Non lus -> exclusions -> recherche Outlook ciblée sur leurs tickets."""
        print('1/3 — Recherche des notifications non lues dans Jira', flush=True)
        unread = self.scan(self.jira, UNREAD_FILTER)
        if not unread:
            return [], []
        print('2/3 — Exclusion des tickets présents dans A traiter', flush=True)
        action = self.scan(self.action)
        excluded = {key for m in action for key in mail_keys(m)}
        ambiguous = {key for m in unread if not m.ticket for key in ticket_keys(m.subject)}
        available = {m.ticket for m in unread if m.ticket} - excluded - ambiguous
        keys = sorted(available if keys is None else available & keys)
        print(f'3/3 — Recherche du dernier mail pour {len(keys)} ticket(s)', flush=True)
        selected = {m.uid: m for m in unread if not m.ticket}
        for offset in range(0, len(keys), 40):
            batch = set(keys[offset:offset + 40])
            # Filtre DASL exécuté dans Outlook, sans API Jira ni index de recherche.
            # LIKE peut retourner ABC-123 pour ABC-12 : vérification exacte ensuite.
            clauses = [f'"urn:schemas:httpmail:subject" LIKE \'%{key}%\'' for key in sorted(batch)]
            records = self.scan(self.jira, '@SQL=(' + ' OR '.join(clauses) + ')')
            found = {m.ticket for m in records if m.ticket in batch}
            if found != batch:
                raise SafetyError('Tickets disparus pendant la recherche ; relancer une analyse')
            for m in records:
                if m.ticket in batch or (not m.ticket and ticket_keys(m.subject) & batch):
                    selected[m.uid] = m
            # Le filtre ne doit pas avoir perdu une notification non lue connue.
            for m in unread:
                if m.ticket in batch and selected.get(m.uid) != m:
                    raise SafetyError('Notifications modifiées pendant la recherche ; relancer une analyse')
            print(f'  {min(offset + 40, len(keys))}/{len(keys)} tickets recherchés', flush=True)
        return sorted(selected.values(), key=lambda m: m.uid), action

    def get(self, record):
        try:
            item = self.ns.GetItemFromID(record.entry_id, record.store_id)
            DIAG.emit('PROPERTY', record, stage='get_item', valid=True)
        except Exception as exc:
            DIAG.error(exc, 'get_item', record)
            raise
        try:
            mail_class = int(item.Class)
            DIAG.emit('PROPERTY', record, stage='mail_class', valid=True)
        except Exception as exc:
            DIAG.error(exc, 'mail_class', record)
            raise
        if mail_class != 43:
            raise SafetyError('Cet élément n’est plus un mail')
        return item

    def content(self, record):
        DIAG.current = record
        DIAG.emit('CONTENT_START', record)
        try:
            item = self.get(record)
            cache = getattr(self, 'cache', None)
            mode = getattr(self, 'mode', None)
            revision = self.revision_token(item, record) if cache is not None and cache.db is not None else None
            payload = cache.get(record, mode, revision) if cache is not None else None
            value = align_entry_id(record, self.record(item, payload is None), self.ns)
            metadata_check(record, value)
            if revision is not None:
                if self.revision_token(item, record) != revision:
                    raise SafetyError('Le contenu a changé pendant la lecture ; relancer ce ticket')
                value = replace(value, revision=revision if value.content_complete else None)
            if payload is not None:
                value = (replace(value, parse_error=payload['error']) if 'error' in payload else
                         replace(value, parsed_state=payload['state']) if mode == 'fermes' else
                         replace(value, relevance=Relevance(payload['relevant'], payload['reason'])))
            elif cache is not None and value.revision is not None:
                # Un cache ne transforme jamais un échec d'extraction en réussite.
                parser = self.parser
                parsed, before = parser.prepare(value.html)
                # Les deux fonctions partagent l'extraction. Analyser l'état
                # avant les commentaires, qui retirent les blocs d'auteur.
                for parse_mode in ('fermes', 'a_traiter'):
                    try:
                        if parse_mode == 'fermes':
                            state = parser.state(value.html, value.body, parsed)
                            value = replace(value, parsed_state=state)
                            cache.put(record, parse_mode, revision, {'state': state})
                        else:
                            relevant = parser.relevance(value.html, value.body, parsed, before)
                            value = replace(value, relevance=relevant)
                            cache.put(record, parse_mode, revision, {'relevant': relevant.relevant, 'reason': relevant.reason})
                    except SafetyError as exc:
                        code = error_code(exc)
                        if code in PARSE_ERRORS:
                            cache.put(record, parse_mode, revision, {'error': code})
                            if parse_mode == mode:
                                value = replace(value, parse_error=code)
            DIAG.emit('CONTENT_OK', record, html_len=len(value.html), body_len=len(value.body))
            return value
        except Exception as exc:
            DIAG.error(exc, 'content', record)
            raise

    @staticmethod
    def revision_token(item, record):
        try:
            modified = item.LastModificationTime
            if not isinstance(modified, datetime):
                return None
            stamp = modified.replace(tzinfo=None).isoformat(timespec='microseconds')
            return hashlib.sha256(json.dumps((stamp, record.subject, record.received.isoformat(), record.folder_id)).encode()).hexdigest()
        except Exception:
            # Facultatif : propriété indisponible -> lecture normale, aucun rejet.
            return None

    def action_contents(self, jira, action, bad, warnings):
        """Lit à la demande, du plus récent vers le plus ancien, par ticket."""
        parser = JiraParser(self.cfg.user_name)
        jg, ag = group(jira), group(action)
        loaded = {}
        processed = 0

        def analyze(m):
            nonlocal processed
            self.review_current = m
            processed += 1
            if processed == 1 or processed % 10 == 0:
                print(f'  {processed} contenu(s) examiné(s)...', flush=True)
            try:
                value = self.content(m)
            except Exception as exc:
                remember_rejection(self, m, 'a_traiter', exc)
                raise
            expected = Mail(m.entry_id, m.store_id, m.folder_id, m.subject,
                            m.received, m.unread, value.html, value.body, True)
            metadata_check(expected, value)
            if value.parse_error:
                exc = SafetyError(PARSE_ERRORS[value.parse_error])
                remember_rejection(self, m, 'a_traiter', exc)
                raise exc
            try:
                relevance = value.relevance or parser.relevance(value.html, value.body)
            except SafetyError as exc:
                remember_rejection(self, m, 'a_traiter', exc)
                raise
            loaded[m.uid] = replace(value, relevance=relevance)
            relevant = relevance.relevant
            DIAG.emit('TICKET_RESULT', m, result='relevant' if relevant else 'not_relevant')
            return relevant

        keys = sorted(set(jg) | set(ag))
        print(f'Recherche du dernier mail pertinent pour {len(keys)} ticket(s).', flush=True)
        print('Les contenus antérieurs à la tâche existante ne sont pas ouverts.', flush=True)
        for index, key in enumerate(keys, 1):
            if key in bad:
                continue
            try:
                existing = ag.get(key, [])
                current = latest(existing) if existing else None
                self.review_current = current
                # Une seule tâche existante est conservée sans réouvrir son corps.
                if len(existing) > 1 and not analyze(current):
                    raise SafetyError('Dernier doublon A traiter non pertinent : contrôle manuel requis')
                found_date = None
                for m in sorted(jg.get(key, []), key=lambda m: m.received, reverse=True):
                    if current and m.received <= current.received:
                        DIAG.emit('TICKET_SKIP', m, result='old_or_equal')
                        break
                    if found_date is not None and m.received < found_date:
                        DIAG.emit('TICKET_SKIP', m, result='older_than_relevant')
                        break
                    if analyze(m):
                        found_date = m.received
                    # Examine les éventuels ex aequo avant de s'arrêter :
                    # deux pertinents de même date doivent rester ambigus.
            except Exception as exc:
                DIAG.error(exc, 'content')
                record = getattr(self, 'review_current', None)
                if record is not None and record.ticket == key:
                    remember_rejection(self, record, 'a_traiter', exc)
                else:
                    for record in jg.get(key, []) + ag.get(key, []):
                        remember_rejection(self, record, 'a_traiter', exc)
                bad.add(key)
                warnings.append(f'{key} : analyse impossible ({exc})')
            if index % 50 == 0 or index == len(keys):
                print(f'  Tickets : {index}/{len(keys)} ; contenus examinés : {processed}', flush=True)
        print(f'Analyse terminée : {processed} contenu(s) examiné(s), au lieu de {len(jira) + len(action)} systématiquement.', flush=True)
        for m in jira + action:
            if not m.ticket:
                warnings.append(f'Ticket absent/ambigu, mail ignoré : {m.subject[:100]}')
        return ([loaded.get(m.uid, m) for m in jira],
                [loaded.get(m.uid, m) for m in action], bad, warnings)

    def snapshot(self, mode, keys=None):
        DIAG.current = None
        self.mode = mode
        if keys is None:
            if not hasattr(self, 'rejections'):
                self.rejections = {}
            self.rejections[mode] = {}
        if mode == 'fermes':
            jira, action = self.closed_metadata(keys)
        else:
            print('A traiter — recherche UNIQUEMENT dans les mails non lus de Jira.', flush=True)
            jira, action = self.scan(self.jira, UNREAD_FILTER), self.scan(self.action)
            if any(not m.unread for m in jira):
                raise SafetyError('Le filtre Outlook a renvoyé des mails lus. Analyse arrêtée avant lecture des contenus.')
        warnings = []
        if keys is not None:
            jira = [m for m in jira if mail_keys(m) & keys]
            action = [m for m in action if mail_keys(m) & keys]
        # Un objet citant plusieurs tickets ne peut être classé ; protège aussi
        # tous ces tickets contre une entrée supplémentaire dans A traiter.
        bad = {key for m in jira + action if not m.ticket for key in ticket_keys(m.subject)}
        for record in jira + action:
            if not record.ticket:
                remember_rejection(self, record, mode, SafetyError('Ticket principal absent ou ambigu dans l’objet'))
                self.rejections[mode][record.uid].code = 'TICKET_AMBIGUOUS'
        if mode == 'a_traiter':
            return self.action_contents(jira, action, bad, warnings)
        needed = set()
        if mode == 'fermes':
            excluded = {key for m in action for key in mail_keys(m)}
            for key, records in group(jira).items():
                if key not in excluded and any(m.unread for m in records):
                    try:
                        needed.add(latest(records).uid)
                    except (SafetyError, TypeError) as exc:
                        bad.add(key)
                        warnings.append(f'{key} : {exc}')
                        for record in records:
                            if record.received == max(m.received for m in records):
                                remember_rejection(self, record, mode, exc)
        print(f'Lecture du contenu de {len(needed)} mail(s) nécessaire(s)...', flush=True)
        processed = 0
        def enrich(records):
            nonlocal processed
            out = []
            for m in records:
                if m.uid in needed:
                    processed += 1
                    if processed == 1 or processed % 10 == 0 or processed == len(needed):
                        print(f'  Contenus : {processed}/{len(needed)}', flush=True)
                    try:
                        loaded = self.content(m)
                        metadata_check(m, loaded)
                        m = loaded
                    except Exception as exc:
                        DIAG.error(exc, 'content', m)
                        bad.add(m.ticket)
                        warnings.append(f'{m.ticket} : corps inaccessible ({exc})')
                        remember_rejection(self, m, mode, exc)
                if not m.ticket:
                    warnings.append(f'Ticket absent/ambigu, mail ignoré : {m.subject[:100]}')
                out.append(m)
            return out
        jira, action = enrich(jira), enrich(action)
        return jira, action, bad, warnings


# --- Aperçu, logging et exécution ------------------------------------------
def make_plan(mode, jira, action, bad, warnings, parser):
    planner = ClosedPlanner if mode == 'fermes' else ActionPlanner
    plan = planner.build([m for m in jira if m.ticket not in bad], action, parser)
    plan.tickets = [t for t in plan.tickets if t.ticket not in bad]
    plan.warnings.extend(warnings)
    DIAG.current = None
    for ticket_plan in plan.tickets:
        record = ticket_plan.incoming or next(iter(ticket_plan.mark + ticket_plan.back), None)
        DIAG.emit('TICKET_RESULT', record, ticket=DIAG.ref('ticket', ticket_plan.ticket),
                  mark=len(ticket_plan.mark), back=len(ticket_plan.back), incoming=ticket_plan.incoming is not None)
    return plan


def preview(plan):
    print('\nAPERÇU — aucune écriture Outlook effectuée')
    count = sum(len(t.mark) for t in plan.tickets)
    print(f'{len(plan.tickets)} ticket(s) ; {count} mail(s) à marquer lus')
    print(f'{sum(len(t.back) for t in plan.tickets)} retour(s) vers Jira ; '
          f'{sum(t.incoming is not None for t in plan.tickets)} entrée(s) dans A traiter')
    for t in plan.tickets:
        print(f'\n{t.ticket} — {t.reason}')
        for kind, records in [('LU dans Jira', t.mark), ('RETOUR Jira (lu/non lu conservé)', t.back),
                              ('VERS A traiter (lu/non lu conservé)', [t.incoming] if t.incoming else [])]:
            for m in records:
                print(f'  {kind} | {m.received.isoformat()} | {"non lu" if m.unread else "lu"} | {m.subject[:100]}')
    for warning in plan.warnings:
        print('IGNORÉ / AVERTISSEMENT :', warning)


def journal(mode):
    DIAG.mode = mode
    DIAG.current = None
    return AnonymousJournal()


class Executor:
    def __init__(self, access, log):
        self.access, self.log = access, log
        self.mode = getattr(access, 'mode', None)

    def checked(self, record):
        item = self.access.get(record)
        actual = self.access.record(item, record.content_loaded and record.revision is None)
        if actual.entry_id != record.entry_id:
            actual = align_entry_id(record, actual, self.access.ns)
        metadata_check(record, actual)
        if record.revision is not None:
            if self.access.revision_token(item, record) != record.revision:
                # Une version différente oblige à relire, mais ne prouve pas
                # que l'assignation ou l'état utilisé pour décider a changé.
                before_revision = self.access.revision_token(item, record)
                refreshed = align_entry_id(record, self.access.record(item, True), self.access.ns)
                metadata_check(record, refreshed)
                parser = self.access.parser
                valid = ((self.mode == 'fermes' and record.parsed_state is not None and
                          parser.state(refreshed.html, refreshed.body) == record.parsed_state) or
                         (self.mode == 'a_traiter' and record.relevance is not None and
                          parser.relevance(refreshed.html, refreshed.body).relevant == record.relevance.relevant))
                stable = refreshed.content_complete and before_revision == self.access.revision_token(item, record)
                DIAG.emit('REVALIDATE', record, field='revision', equal=valid and stable)
                if not valid or not stable:
                    raise SafetyError('La décision a changé avant écriture ; relancer ce ticket')
        elif actual != record:
            for field in ('html', 'body', 'content_loaded'):
                before, after = getattr(record, field), getattr(actual, field)
                if before != after:
                    DIAG.emit('REVALIDATE', record, field=field, equal=False,
                              expected_len=len(before) if isinstance(before, str) else None,
                              actual_len=len(after) if isinstance(after, str) else None)
            raise SafetyError('Mail changé depuis l’aperçu ; analyse à refaire')
        DIAG.emit('REVALIDATE', record, equal=True)
        return item

    def move(self, record, target):
        item = self.checked(record)
        moved = item.Move(target)
        if moved is None or str(moved.Parent.EntryID) != str(target.EntryID):
            raise SafetyError('Résultat du déplacement indéterminé ; arrêter et contrôler Outlook')
        if bool(moved.UnRead) != record.unread:
            moved.UnRead = record.unread
            moved.Save()
        if bool(moved.UnRead) != record.unread:
            raise SafetyError('État lu/non lu non conservé après déplacement')
        DIAG.emit('WRITE', record, result='move')
        self.log.info('%s | DÉPLACÉ | %s -> %s | %s', record.ticket, record.folder_id, target.Name, record.entry_id)
        return moved

    def apply(self, plan):
        self.mode = plan.mode
        if plan.mode == 'fermes' and any(t.back or t.incoming for t in plan.tickets):
            raise SafetyError('La fonction Fermés ne peut pas déplacer de mails')
        for t in plan.tickets:
            if any(m.folder_id != str(self.access.jira.EntryID) for m in t.mark):
                raise SafetyError('Lecture autorisée uniquement dans Jira')
            if any(m.folder_id != str(self.access.action.EntryID) for m in t.back):
                raise SafetyError('Retour autorisé uniquement depuis A traiter')
            if t.incoming and t.incoming.folder_id != str(self.access.jira.EntryID):
                raise SafetyError('Entrée autorisée uniquement depuis Jira')
        changed = 0
        for t in plan.tickets:
            # Dernière revalidation locale avant le groupe d'opérations du ticket.
            operations = t.mark + t.back + ([t.incoming] if t.incoming else [])
            operation_ids = {m.uid for m in operations}
            for m in t.check:
                if m.uid not in operation_ids:
                    self.checked(m)
            if len(operations) > 1:
                for m in operations:
                    self.checked(m)
            # Retourner l'ancien d'abord pour ne jamais créer un doublon nouveau.
            # En cas d'échec on ARRÊTE ; aucune entrée n'est faite après un retour raté.
            for m in t.back:
                self.move(m, self.access.jira)
                changed += 1
            if t.incoming:
                self.move(t.incoming, self.access.action)
                changed += 1
            for m in t.mark:
                if m.folder_id != str(self.access.jira.EntryID):
                    raise SafetyError('Lecture autorisée uniquement dans Jira')
                item = self.checked(m)
                item.UnRead = False
                item.Save()
                if bool(item.UnRead):
                    raise SafetyError('Le mail n’a pas été enregistré comme lu')
                DIAG.emit('WRITE', m, result='mark')
                self.log.info('%s | MARQUÉ LU | %s', t.ticket, m.entry_id)
                changed += 1
            print(f'{t.ticket} : {len(t.mark)} marqué(s) lu(s), {len(t.back)} retour(s), '
                  f'{int(t.incoming is not None)} entrée dans A traiter.', flush=True)
        return changed


def decision_scope(snapshot, keys):
    """Inclut aussi les objets multi-tickets et A traiter : ils peuvent interdire l'action."""
    return ([m for m in snapshot[0] if mail_keys(m) & keys],
            [m for m in snapshot[1] if mail_keys(m) & keys],
            snapshot[2] & keys, [])


def operation_signature(plan):
    """Compare les décisions et les propriétés des seuls objets à modifier.
    Les représentations Body/HTML sont réanalysées, pas comparées littéralement.
    Aucun mail nouvellement découvert n'est ajouté aux opérations approuvées.
    """
    def identity(m):
        return (m.uid, m.folder_id, m.subject, m.received, m.unread)
    return {t.ticket: (frozenset(identity(m) for m in t.mark),
                       frozenset(identity(m) for m in t.back),
                       identity(t.incoming) if t.incoming else None)
            for t in plan.tickets if t.active}


def snapshot_diagnostic(before, after):
    """Détail d'une revalidation refusée ; ne sérialise jamais les snapshots."""
    for index, role in ((0, 'jira'), (1, 'action')):
        previous = {m.uid: m for m in before[index]}
        current = {m.uid: m for m in after[index]}
        for uid in set(previous) | set(current):
            old, new = previous.get(uid), current.get(uid)
            if old is None or new is None:
                DIAG.emit('REVALIDATE', new or old, role=role, result='added' if old is None else 'removed')
            elif old != new:
                try:
                    metadata_check(old, new)
                except SafetyError:
                    pass  # Le refus est déjà décidé par le snapshot complet.
                if not old.content_loaded or not new.content_loaded:
                    continue  # Un résultat en cache n'est pas un corps devenu vide.
                for field in ('html', 'body'):
                    x, y = getattr(old, field), getattr(new, field)
                    if x != y:
                        DIAG.emit('REVALIDATE', old, field=field, equal=False,
                                  expected_len=len(x) if isinstance(x,str) else None,
                                  actual_len=len(y) if isinstance(y,str) else None)


def run_function(mode, access, parser):
    log = journal(mode)
    try:
        _run_function(mode, access, parser, log)
    except Exception as exc:
        log.error('ERREUR / ARRÊT : %s', exc)
        raise


def _run_function(mode, access, parser, log):
    log.info('DÉBUT ANALYSE | Jira=%s | A traiter=%s', access.jira.FolderPath, access.action.FolderPath)
    DIAG.analyses += 1
    DIAG.current = None
    DIAG.emit('ANALYSIS_START', analyses=DIAG.analyses)
    snapshot = access.snapshot(mode)
    plan = make_plan(mode, *snapshot, parser)
    if isinstance(access, OutlookAccess):
        for refused in plan.rejections:
            remember_rejection(access, refused.record, mode, SafetyError(refused.detail))
        count = len(getattr(access, 'rejections', {}).get(mode, {}))
        if count:
            print(f'{count} mail(s) rejeté(s) : option 4 du menu pour les examiner.', flush=True)
    if getattr(access, 'cache', None) is not None:
        access.cache.flush()
        print(f'Cache de la session : {access.cache.hits} analyse(s) réutilisée(s), '
              f'{access.cache.misses} contenu(s) à analyser.', flush=True)
    DIAG.current = None
    DIAG.emit('PLAN', tickets=len(plan.tickets), mark=sum(len(t.mark) for t in plan.tickets),
              back=sum(len(t.back) for t in plan.tickets), incoming=sum(t.incoming is not None for t in plan.tickets),
              warnings=len(plan.warnings), blocked=len(snapshot[2]))
    preview(plan)
    for warning in plan.warnings:
        log.warning(warning)
    if not plan.active:
        print('\nAucune opération. Aucun accord demandé.')
        DIAG.emit('SUMMARY', result='no_ops')
        log.info('AUCUNE OPÉRATION')
        return
    log.info('APERÇU | %s', [(t.ticket, len(t.mark), len(t.back), t.incoming is not None) for t in plan.tickets])
    approved = input('\nTape exactement OUI pour appliquer : ') == 'OUI'
    DIAG.emit('CONFIRM', confirmed=approved)
    if not approved:
        print('Annulé.')
        log.info('ANNULÉ')
        return
    keys = {ticket.ticket for ticket in plan.tickets}
    print('\nAccord reçu — vérification des décisions approuvées...', flush=True)
    current_snapshot = (access.snapshot(mode, keys=keys) if isinstance(access, OutlookAccess)
                        else access.snapshot(mode))
    before, after = decision_scope(snapshot, keys), decision_scope(current_snapshot, keys)
    current_plan = make_plan(mode, *after, parser)
    if getattr(access, 'cache', None) is not None:
        access.cache.flush()
    equal = operation_signature(plan) == operation_signature(current_plan)
    DIAG.emit('REVALIDATE', stage='snapshot', scope='approved_tickets', equal=equal,
              tickets=len(keys), before_rows=len(before[0]) + len(before[1]),
              after_rows=len(after[0]) + len(after[1]))
    if not equal:
        snapshot_diagnostic(before, after)
        old_ops, new_ops = operation_signature(plan), operation_signature(current_plan)
        for key in keys:
            if old_ops.get(key) != new_ops.get(key):
                DIAG.emit('REVALIDATE', ticket=DIAG.ref('ticket', key), stage='execute', code='CHANGED')
                print(f'{key} : les opérations proposées ont changé ; elles ne sont pas appliquées.', flush=True)
        raise SafetyError('Les opérations approuvées ne sont plus valides (candidat, état ou dossier). '
                          'Aucune écriture : relance la fonction.')
    try:
        print('Décisions confirmées — application des opérations...', flush=True)
        count = Executor(access, log).apply(current_plan)
        cache = getattr(access, 'cache', None)
        DIAG.emit('SUMMARY', result='complete', count=count,
                  cache_hits=cache.hits if cache is not None else 0,
                  cache_misses=cache.misses if cache is not None else 0)
        log.info('TERMINÉ | %s opérations réussies', count)
        print(f'Terminé : {count} opération(s). Log : jira_{mode}_anonyme.log')
    except Exception as exc:
        log.exception('ARRÊT | Des opérations précédentes peuvent déjà être appliquées : %s', exc)
        raise SafetyError(f'Arrêt au premier échec : {exc}. Contrôle le log et Outlook avant de relancer ; '
                          'les opérations déjà réussies sont conservées, aucun mail supprimé.') from exc


REJECTION_LABELS = {
    'ASSIGN_AMBIGUOUS': 'Assignation : ancienne/nouvelle valeur non distinguées',
    'ASSIGN_MULTIPLE': 'Assignation : plusieurs valeurs différentes',
    'HTML_CONTAINER': 'Assignation : champ HTML non localisé',
    'STATE_MISSING': 'État : aucun champ ou badge accepté',
    'STATE_MULTIPLE': 'État : plusieurs valeurs différentes',
    'STATE_CONFLICT': 'État : texte et HTML contradictoires',
    'STATE_UNKNOWN': 'État : nouvelle valeur non reconnue',
    'STATE_UNSAFE': 'État : champ hors contexte',
    'TICKET_AMBIGUOUS': 'Ticket : principal absent ou ambigu',
    'EQUAL_DATES': 'Date : plusieurs derniers mails ex æquo',
}


def rejection_rows(access):
    rows = [r for bucket in getattr(access, 'rejections', {}).values() for r in bucket.values()]
    return sorted(rows, key=lambda r: (r.code, r.mode, r.record.received, r.record.uid))


def review_excerpt(text, code):
    """Extrait local lisible ; les lignes portent les numéros du texte nettoyé."""
    lines = [line.strip() for line in str(text or '').splitlines() if line.strip()]
    pattern = ASSIGN_RE if code.startswith('ASSIGN') or code == 'HTML_CONTAINER' else LABEL_STATE_RE
    found = [i for i, line in enumerate(lines) if pattern.match(norm(line))]
    selected = set(range(min(35, len(lines))))
    for index in found:
        selected.update(range(max(0, index - 2), min(len(lines), index + 7)))
    selected = sorted(selected)[:90]
    return '\n'.join(f'{i+1:>3} | {lines[i]}' for i in selected) or '(aucun texte)'


def inspect_rejection(access, parser, refused, number, open_outlook=True):
    record = refused.record
    ref = DIAG.ref('mail', record.uid)
    DIAG.current = record
    DIAG.mode = refused.mode
    DIAG.emit('REJECTION', record, code=refused.code, count=number, mode=refused.mode)
    print(f'\nR{number:03} — {REJECTION_LABELS.get(refused.code, refused.code)}')
    print(f'Fonction : {"A traiter" if refused.mode == "a_traiter" else "Fermés"}')
    print(f'Objet : {record.subject}\nDate : {record.received.isoformat()}')
    print(f'Refus lors de l’analyse : {refused.detail}')
    print(f'Nom configuré : {access.cfg.user_name}')
    item = access.get(record)
    fresh = access.record(item, True)
    try:
        result = (parser.relevance(fresh.html, fresh.body) if refused.mode == 'a_traiter'
                  else parser.state(fresh.html, fresh.body))
        if isinstance(result, Relevance):
            print(f'Lecture actuelle : {result.reason if result.relevant else "pas de nouvelle assignation exacte ni de mention retenue"}')
        else:
            print(f'État actuellement reconnu : {result}')
        if refused.code.startswith(('STATE_', 'ASSIGN_')):
            print('Le refus de parsing n’est plus reproduit actuellement ; le mail a pu évoluer.')
    except SafetyError as exc:
        print(f'Raison précise reproduite maintenant : {exc}')
    cleaned = parser.soup(fresh.html).get_text('\n', strip=True) if fresh.html else fresh.body
    print('\nEXTRAIT VU PAR LE PARSEUR (HTML nettoyé ; anciennes valeurs barrées retirées)')
    print(review_excerpt(cleaned, refused.code))
    print('\nEXTRAIT DU TEXTE OUTLOOK (Body ; peut mélanger anciennes et nouvelles valeurs)')
    print(review_excerpt(fresh.body, refused.code))
    print('\nCompare avec le mail ouvert : quelle est la NOUVELLE valeur ? Est-elle barrée ?')
    print(f'Retour à Clara : R{number:03} / {ref} / {refused.code} : [ton observation]')
    print('Les objets et extraits ci-dessus restent locaux. Partage la référence et ton observation, pas cette console.')
    if open_outlook:
        item.Display(False)
        print('Mail ouvert dans Outlook. Reviens ici pour choisir un autre numéro.')


def collect_review_rejections(access, parser):
    """Complète les fonctions pas encore analysées ; aucun plan appliqué."""
    for mode in ('a_traiter', 'fermes'):
        if mode in getattr(access, 'rejections', {}):
            continue
        print(f'Recherche des rejets — {"A traiter" if mode == "a_traiter" else "Fermés"} (cache réutilisé, sans tri)...', flush=True)
        DIAG.mode = mode
        DIAG.analyses += 1
        DIAG.emit('ANALYSIS_START', analyses=DIAG.analyses)
        snapshot = access.snapshot(mode)
        plan = make_plan(mode, *snapshot, parser)
        for refused in plan.rejections:
            remember_rejection(access, refused.record, mode, SafetyError(refused.detail))
        if getattr(access, 'cache', None) is not None:
            access.cache.flush()


def review_rejections(access, parser):
    rows = rejection_rows(access)
    if not rows:
        print('Aucun rejet dans les analyses examinées.')
        return
    print('\nEXAMINER LES REJETS — résultats de la dernière analyse de chaque fonction')
    print('Aucune opération de tri. Ouvrir un mail peut le marquer lu selon tes réglages Outlook.')
    counts = defaultdict(int)
    for row in rows:
        counts[row.code] += 1
    for code, count in sorted(counts.items()):
        print(f'  {count:>3} : {REJECTION_LABELS.get(code, code)}')
    print('A = assignations ; E = états ; T = tickets ; X = tous ; 0 = retour au menu.')
    print('Tape un numéro (ex. 3 ou R003) pour afficher le détail et ouvrir le mail.')
    # Un exemple par motif au départ ; filtres pour afficher les autres.
    seen = set()
    for number, row in enumerate(rows, 1):
        if row.code not in seen:
            print(f'R{number:03} | {row.record.received:%d.%m.%Y %H:%M} | {row.record.subject[:100]}')
            seen.add(row.code)
    while True:
        command = input('Rejets : ').strip().upper()
        if command in ('', '0', 'Q'):
            return
        if command in ('A', 'E', 'T', 'X'):
            for number, row in enumerate(rows, 1):
                keep = (command == 'X' or command == 'A' and (row.code.startswith('ASSIGN') or row.code == 'HTML_CONTAINER')
                        or command == 'E' and row.code.startswith('STATE')
                        or command == 'T' and row.code == 'TICKET_AMBIGUOUS')
                if keep:
                    print(f'R{number:03} | {REJECTION_LABELS.get(row.code, row.code)} | {row.record.received:%d.%m.%Y %H:%M} | {row.record.subject[:100]}')
            continue
        value = command[1:] if command.startswith('R') else command
        if not value.isdecimal() or not 1 <= int(value) <= len(rows):
            print('Tape un numéro affiché, A, E, T, X ou 0.')
            continue
        number = int(value)
        try:
            inspect_rejection(access, parser, rows[number - 1], number)
        except Exception as exc:
            DIAG.error(exc, 'content', rows[number - 1].record)
            print(f'Impossible d’ouvrir ce mail actuellement : {exc}')


def main():
    global DIAG
    DIAG = AnonymousDiagnostic(BASE)
    DIAG.emit('SESSION', schema=3, build=hashlib.sha256(Path(__file__).read_bytes()).hexdigest()[:12],
              major=sys.version_info.major, minor=sys.version_info.minor, patch=sys.version_info.micro, windows=sys.platform == 'win32')
    print(f'OUTLOOK / JIRA — {VERSION}', flush=True)
    print(f'Fichier exécuté : {Path(__file__).resolve()}', flush=True)
    print('Empreinte : ' + hashlib.sha256(Path(__file__).read_bytes()).hexdigest()[:12], flush=True)
    config_path = BASE / 'jira_outlook_config.json'
    cfg = Config.load(config_path)
    DIAG.emit('CONFIG', valid=True, cached=bool(cfg.entry_id and cfg.store_id))
    parser = JiraParser(cfg.user_name)
    print('Diagnostic à partager : jira_diagnostic_anonyme.log (créé automatiquement).', flush=True)
    access = None
    print(f'OUTLOOK / JIRA — utilisateur : {cfg.user_name}')
    while True:
        print('\n1 - Marquer comme lus les Jira fermés\n2 - Gérer le dossier "A traiter"\n3 - Quitter\n4 - Examiner les rejets')
        choice = input('Choix : ')
        if choice == '3':
            return
        if choice == '4':
            try:
                if access is None:
                    access = OutlookAccess(cfg, config_path)
                collect_review_rejections(access, parser)
                review_rejections(access, parser)
            except Exception as exc:
                DIAG.error(exc, 'main')
                print(f'Inspection impossible : {exc}')
            continue
        if choice not in ('1', '2'):
            print('Choisis 1, 2 ou 3.')
            continue
        try:
            if access is None:
                access = OutlookAccess(cfg, config_path)
                print(f'Jira : {access.jira.FolderPath}\nA traiter : {access.action.FolderPath}')
            run_function('fermes' if choice == '1' else 'a_traiter', access, parser)
        except Exception as exc:
            DIAG.error(exc, 'main')
            print(f'ERREUR : {exc}')
            # Réinitialise la résolution au prochain essai (dossier déplacé/supprimé).
            access = None


if __name__ == '__main__':
    try:
        main()
    except (EOFError, KeyboardInterrupt):
        print('\nArrêt demandé.')
    except Exception as exc:
        DIAG.error(exc, 'main')
        print(f'ERREUR : {exc}')
        sys.exit(1)
    finally:
        DIAG.emit('SUMMARY', analyses=DIAG.analyses, error_count=DIAG.errors)
        DIAG.close()
