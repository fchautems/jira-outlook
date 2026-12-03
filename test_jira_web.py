import unittest
import threading
import tempfile
import sys
from pathlib import Path
from http.server import HTTPServer
from urllib.request import Request, urlopen
from datetime import datetime, timedelta, timezone
from types import SimpleNamespace
from unittest.mock import patch
from io import StringIO
from contextlib import redirect_stdout

import jira_web as w
from jira_outlook_v8 import Mail, SafetyError

ME = {'accountId': 'a-123', 'key': 'fred', 'name': 'fred', 'displayName': 'Frédéric Chautems'}
OTHER = {'accountId': 'b-987', 'key': 'bob', 'name': 'bob', 'displayName': 'Bob'}
DATE = datetime(2026, 12, 1, tzinfo=timezone.utc)


def mail(n, folder='J', unread=True, subject='[JIRA] ABC-123'):
    return Mail(str(n), 'S', folder, subject, DATE + timedelta(hours=n), unread)


def facts(status='Ouverte', assigned=False, mentioned=False, fingerprint='v1'):
    return w.JiraFacts('ABC-123', status, assigned, mentioned, fingerprint)


class Response:
    def __init__(self, data, status=200):
        self.data = data
        self.status_code = status
    def json(self):
        return self.data


class FakeSession:
    def __init__(self, issue, pages, me=ME, fields=None):
        self.issue, self.pages, self.me, self.fields = issue, pages, me, fields or []
        self.calls = []
    def get(self, url, **kwargs):
        self.calls.append((url, kwargs))
        if url.endswith('/myself'):
            return Response(self.me)
        if url.endswith('/field'):
            return Response(self.fields)
        if url.endswith('/comment'):
            return Response(self.pages[kwargs['params']['startAt']]) if kwargs['params']['startAt'] in self.pages else Response({},403)
        return Response(self.issue)


def client(status='Ouverte', assignee=OTHER, pages=None):
    issue = {'key': 'ABC-123', 'fields': {'status': {'name': status}, 'assignee': assignee}}
    c = object.__new__(w.JiraClient)
    c.url = 'https://jira.example.invalid'
    c._me = None
    c.env_path = w.BASE / 'jira_api.env'
    c.session = FakeSession(issue, pages if pages is not None else {0: {'comments': [], 'startAt': 0, 'total': 0}})
    return c


class FakeAccess:
    def __init__(self, jira, action=()):
        self.jira = SimpleNamespace(EntryID='J', Name='Jira')
        self.action = SimpleNamespace(EntryID='A', Name='A traiter')
        self.jira_rows = list(jira)
        self.action_rows = list(action)
        self.items = {}
        self.writes = []
        self.scans = 0
        self.ticket_scans = []
        self.mode = None
    def scan(self, folder):
        self.scans += 1
        return list(self.jira_rows if folder.EntryID == 'J' else self.action_rows)
    def scan_ticket(self, key):
        self.ticket_scans.append(key)
        return ([m for m in self.jira_rows if key in w.mail_keys(m)],
                [m for m in self.action_rows if key in w.mail_keys(m)])
    def get(self, record):
        access = self
        class Item:
            def __init__(self):
                self.UnRead = record.unread
                self.record = record
                self.Parent = access.jira if record.folder_id == 'J' else access.action
            def Save(self):
                access.writes.append(('read', self.record.entry_id, self.UnRead))
                self.record = w.replace(self.record, unread=self.UnRead)
            def Move(self, dest):
                access.writes.append(('move', self.record.entry_id, dest.EntryID))
                self.Parent = dest
                self.record = w.replace(self.record, folder_id=dest.EntryID)
                return self
        item = self.items.setdefault(record.uid, Item())
        return item
    def record(self, item, contents=False):
        return item.record


class PilotTests(unittest.TestCase):
    def test_status_closed_marks_unread_in_both_folders(self):
        plan = w.propose('ABC-123', facts('Fermée'), [mail(1), mail(2, unread=False)], [mail(3, 'A')])
        self.assertEqual(plan.operation, 'read')
        self.assertEqual({m.entry_id for m in plan.mails}, {'1', '3'})
        self.assertEqual(w.propose('ABC-123', facts('Vérifiée'), [mail(1)], []).operation, 'none')

    def test_current_assignee_moves_newest_unread(self):
        plan = w.propose('ABC-123', facts(assigned=True, mentioned=None), [mail(1), mail(2)], [])
        self.assertEqual(plan.operation, 'move_read')
        self.assertEqual(plan.mails[0].entry_id, '2')
        self.assertEqual({m.entry_id for m in plan.mails}, {'1', '2'})
        self.assertEqual(w.propose('ABC-123', facts(assigned=False), [mail(1)], []).operation, 'none')

    def test_mention_without_assignment_moves(self):
        plan = w.propose('ABC-123', facts(mentioned=True), [mail(1)], [])
        self.assertEqual(plan.operation, 'move')
        self.assertIn('Mention', plan.note)

    def test_read_mail_returned_to_jira_acknowledges_old_mention(self):
        c = client(pages={0: {'startAt': 0, 'total': 1, 'comments': [
            {'id': '7', 'created': (DATE - timedelta(hours=1)).isoformat(),
             'updated': (DATE - timedelta(hours=1)).isoformat(), 'body': '[~fred] regarde'}]}})
        old_mention = c.facts('ABC-123', full=True)
        self.assertTrue(old_mention.mentioned)
        jira = [mail(1, unread=False)] + [mail(n) for n in range(2, 8)]
        plan = w.propose('ABC-123', old_mention, jira, [])
        self.assertEqual(plan.operation, 'none')
        self.assertEqual(w.manual_read('ABC-123', old_mention, jira, []).operation, 'read_jira')
        view = w.GlobalPreview((plan,), {}, len(jira), 0, 6, 0, 0, 0, 0)
        page = w.table_page(view, 'nonce', 'csrf', '').decode()
        self.assertIn('Mention @ antérieure à un mail Jira déjà lu', page)
        self.assertIn('data-kind="other"', page)
        self.assertNotIn('value="ABC-123" aria-label="Sélectionner ABC-123" checked', page)
        self.assertEqual(w.propose('ABC-123', w.replace(old_mention, mention_time=None), jira, []).operation, 'none')

        # Une nouvelle mention après ce mail lu redevient une tâche.
        c.session.pages[0]['comments'].append({
            'id': '8', 'created': (DATE + timedelta(hours=8)).isoformat(),
            'body': '@Frédéric Chautems regarde à nouveau'})
        c.session.pages[0]['total'] = 2
        new_mention = c.facts('ABC-123', full=True)
        fresh_plan = w.propose('ABC-123', new_mention, jira, [])
        self.assertEqual(fresh_plan.operation, 'move_read')
        self.assertEqual(len(fresh_plan.mails), 6)
        # L'assignation actuelle garde sa priorité même avec une ancienne mention.
        assigned = w.replace(old_mention, assignee=True)
        self.assertEqual(w.propose('ABC-123', assigned, jira, []).operation, 'move_read')

    def test_no_duplicate_and_ambiguous_subject(self):
        self.assertEqual(w.propose('ABC-123', facts(mentioned=True), [mail(1)], [mail(2,'A')]).operation, 'none')
        with self.assertRaises(SafetyError):
            w.propose('ABC-123', facts('Fermée'), [mail(1, subject='Références ABC-123 et XYZ-9')], [])

    def test_identity_strongest_common_field(self):
        self.assertFalse(w.same_user({'accountId': 'someone-else', 'key': 'fred'}, ME))
        self.assertTrue(w.same_user({'accountId': 'a-123'}, ME))
        self.assertFalse(w.same_user({'displayName': ME['displayName']}, ME))

    def test_mention_formats_and_boundaries(self):
        for body in ('Bonjour @Frédéric Chautems, peux-tu voir ?',
                     'Bonjour @Frederic   Chautems.', '[~accountid:a-123] regarde', '[~fred] regarde'):
            with self.subTest(body=body):
                self.assertTrue(w.mention_in_body(body, ME))
        for body in ('Frédéric Chautems', '@Frédéric Chautemson', '[~accountid:a-1234]', '[~bob]'):
            with self.subTest(body=body):
                self.assertFalse(w.mention_in_body(body, ME))

    def test_comment_pagination_and_no_shortcut_for_unassigned(self):
        pages = {0: {'comments': [{'id':'1','body':'Bonjour Bob'}], 'startAt':0, 'total':2},
                 1: {'comments': [{'id':'2','body':'[~accountid:a-123]'}], 'startAt':1, 'total':2}}
        c = client(pages=pages)
        f = c.facts('ABC-123')
        self.assertTrue(f.mentioned)
        self.assertFalse(f.assignee)
        self.assertEqual([x[1]['params']['startAt'] for x in c.session.calls if x[0].endswith('/comment')], [0,1])

    def test_closed_works_without_comments_endpoint(self):
        c = client(status='Fermée', pages={})
        f = c.facts('ABC-123')
        self.assertTrue(f.closed)
        self.assertIsNone(f.mentioned)
        self.assertFalse(any(x[0].endswith('/comment') for x in c.session.calls))

    def test_incomplete_comment_page_refuses(self):
        c = client(pages={0: {'comments': [], 'startAt': 0, 'total': 1}})
        with self.assertRaises(SafetyError):
            c.facts('ABC-123')

    def test_apply_aborts_when_jira_changes(self):
        access = FakeAccess([mail(1)])
        state = {'facts': facts('Fermée')}
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: state['facts']), outlook_factory=lambda: access)
        preview = pilot.analyze('ABC-123')
        state['facts'] = facts('Ouverte')
        with self.assertRaises(SafetyError):
            pilot.apply(preview)
        self.assertEqual(access.writes, [])

    def test_apply_one_ticket_move_and_no_replay(self):
        access = FakeAccess([mail(1), mail(2, subject='[JIRA] XYZ-9')])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts(assigned=True)), outlook_factory=lambda: access)
        preview = pilot.analyze('ABC-123')
        self.assertEqual(pilot.apply(preview), 1)
        self.assertEqual(access.writes, [('move','1','A')])

    def test_apply_closed_reads_both_folders(self):
        access = FakeAccess([mail(1)], [mail(2,'A')])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts('Fermée')),
                        outlook_factory=lambda: access)
        self.assertEqual(pilot.apply(pilot.analyze('ABC-123')), 2)
        self.assertEqual({row[:2] for row in access.writes}, {('read','1'), ('read','2')})

    def test_local_web_preview_confirm_and_origin_check(self):
        access = FakeAccess([mail(1)])
        class Client:
            url = 'https://jira.example.invalid'
            def facts(self, key, full=False):
                return facts('Fermée')
            def facts_many(self, keys, full=False):
                return {key: self.facts(key, full) for key in keys}, {}
        pilot = w.Pilot(jira_factory=Client,
                        outlook_factory=lambda: access)
        class Local(w.Handler):
            pass
        Local.pilot, Local.pending, Local.csrf = pilot, None, 'test-csrf'
        server = HTTPServer(('127.0.0.1', 0), Local)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            base = f'http://127.0.0.1:{server.server_port}'
            with urlopen(base + '/') as response:
                self.assertIn('Vue globale · 1 Jira distincts', response.read().decode())
            req = Request(base + '/preview', data=b'ticket=ABC-123', method='POST')
            with urlopen(req) as response:
                self.assertIn('Confirmer pour ce ticket', response.read().decode())
            nonce = Local.pending[0]
            req = Request(base + '/apply', data=f'nonce={nonce}&csrf=test-csrf'.encode(), method='POST')
            req.add_header('Origin', 'https://evil.invalid')
            from urllib.error import HTTPError
            with self.assertRaises(HTTPError) as error:
                urlopen(req)
            self.assertEqual(error.exception.code, 403)
            self.assertEqual(access.writes, [])
            req = Request(base + '/apply', data=f'nonce={nonce}&csrf=test-csrf'.encode(), method='POST')
            with urlopen(req) as response:
                self.assertIn('Terminé', response.read().decode())
            self.assertEqual(len(access.writes), 1)
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

    def test_startup_shows_address_before_browser_attempt(self):
        class Server:
            server_port = 42345
            def serve_forever(self):
                raise KeyboardInterrupt
            def server_close(self):
                pass
        output = StringIO()
        with patch.object(w.sys, 'platform', 'win32'), \
             patch.object(w, 'choose_files', return_value=(w.BASE/'jira_api.env', w.BASE/'jira_outlook_config.json')), \
             patch.object(w, 'HTTPServer', return_value=Server()), \
             patch.object(w.os, 'startfile', create=True) as start, \
             redirect_stdout(output):
            self.assertEqual(w.main(), 0)
        self.assertIn('http://127.0.0.1:42345/', output.getvalue())
        start.assert_called_once_with('http://127.0.0.1:42345/')

    def test_old_batch_form_now_opens_complete_table(self):
        access = FakeAccess([mail(1), mail(2, subject='[JIRA] XYZ-9')])
        class Client:
            url = 'https://jira.example.invalid'
            def facts(self, key, full=False):
                return w.JiraFacts(key, 'Fermée', False, None, key)
            def facts_many(self, keys, full=False):
                return {key: self.facts(key) for key in keys}, {}
        class Local(w.Handler):
            pass
        Local.pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda: access)
        Local.pending, Local.overview, Local.csrf = None, None, 'test-csrf'
        server = HTTPServer(('127.0.0.1', 0), Local)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            base = f'http://127.0.0.1:{server.server_port}'
            req = Request(base + '/preview-batch', data=b'limit=10&offset=0', method='POST')
            with urlopen(req) as response:
                page = response.read().decode()
            self.assertIn('Vue globale · 2 Jira distincts', page)
            self.assertNotIn('Voir les suivants', page)
            self.assertEqual(access.writes, [])
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

    def test_jira_recheck_happens_after_mail_preflight(self):
        access = FakeAccess([mail(1)])
        calls = []
        original_get = access.get
        def tracked_get(record):
            calls.append('outlook')
            return original_get(record)
        access.get = tracked_get
        def get_facts(key):
            calls.append('jira')
            return facts('Fermée')
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=get_facts), outlook_factory=lambda: access)
        preview = pilot.analyze('ABC-123')
        calls.clear()
        self.assertEqual(pilot.apply(preview), 1)
        self.assertEqual(calls, ['outlook', 'jira', 'outlook'])

    def test_full_jira_fields_show_version_and_mentions_on_closed_ticket(self):
        c = client(status='Fermée')
        c.session.issue['fields'].update(summary='Calcul du montant', customfield_123=[{'name':'27R03'}])
        c.session.fields = [{'id':'customfield_123','name':'Version ciblée'}]
        c.session.pages = {0: {'startAt':0,'total':1,'comments':[{'id':'7','body':'Bonjour [~accountid:a-123]'}]}}
        result = c.facts('ABC-123', full=True)
        self.assertEqual(result.title, 'Calcul du montant')
        self.assertEqual(result.versions, ('27R03',))
        self.assertTrue(result.mentioned)

    def test_plural_target_version_field_and_select_value(self):
        c = client(status='Fermée')
        c.session.issue['fields']['customfield_456'] = [{'value':'27R04'}]
        c.session.fields = [{'id':'customfield_456','name':'Version(s) ciblée(s)'}]
        result = c.facts('ABC-123', full=True)
        self.assertEqual(result.versions, ('27R04',))
        self.assertTrue(result.version_known)

    def test_closed_still_actionable_when_comment_endpoint_is_denied(self):
        c = client(status='Fermée', pages={})
        result = c.facts('ABC-123', full=True)
        self.assertTrue(result.closed)
        self.assertIsNone(result.mentioned)
        self.assertIn('Non vérifié', w.table_page(w.GlobalPreview((w.propose('ABC-123',result,[mail(1)],[]),),{},1,0,1,0,0,0,0),
                                                  'n','c','').decode())

    def test_global_manual_read_excludes_todo_and_action_folder(self):
        access = FakeAccess([mail(1), mail(2, subject='[JIRA] XYZ-9')],
                            [mail(3,'A',subject='[JIRA] DEF-12')])
        class Client:
            url = 'https://jira.example.invalid'
            def facts(self, key, full=False):
                return w.JiraFacts(key, 'En analyse' if key == 'XYZ-9' else 'Vérifiée' if key == 'DEF-12' else 'Fermée',
                                   key == 'XYZ-9', False, key, key+' résumé', ('27R03',))
            def facts_many(self, keys, full=False):
                return {k:self.facts(k, full) for k in keys}, {}
        pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda: access)
        view = pilot.analyze_all()
        self.assertEqual((view.jira_unread, view.action_unread), (2, 1))
        self.assertEqual(len(view.plans), 3)
        review = pilot.review_selection(view, ['ABC-123','XYZ-9'], 'read')
        self.assertEqual([(p.facts.key,p.operation) for p in review.plans],
                         [('ABC-123','read_jira'), ('XYZ-9','none')])
        self.assertEqual(pilot.apply_selection(review), (1,1))
        self.assertEqual(access.writes, [('read','1',False)])
        self.assertEqual(w.manual_read('ABC-123', facts('Fermée'), [mail(1)], [mail(4,'A')]).operation, 'none')

    def test_global_automatic_applies_closed_and_move_with_old_reads(self):
        access = FakeAccess([mail(1), mail(2, subject='[JIRA] XYZ-9'),
                             mail(3, subject='[JIRA] XYZ-9')])
        class Client:
            url = 'https://jira.example.invalid'
            def facts(self, key, full=False):
                return w.JiraFacts(key, 'En analyse' if key == 'XYZ-9' else 'Fermée',
                                   key == 'XYZ-9', False, key)
            def facts_many(self, keys, full=False):
                return {k:self.facts(k, full) for k in keys}, {}
        pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda:access)
        view = pilot.analyze_all()
        review = pilot.review_selection(view, ['ABC-123','XYZ-9'], 'automatic')
        self.assertEqual(pilot.apply_selection(review), (2,3))
        self.assertEqual(access.writes, [('read','1',False),('move','3','A'),('read','2',False)])

    def test_move_marks_older_notifications_read(self):
        access = FakeAccess([mail(1), mail(2)])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts(assigned=True)),
                        outlook_factory=lambda: access)
        plan = pilot.analyze('ABC-123')
        self.assertEqual(plan.operation, 'move_read')
        self.assertEqual(pilot.apply(plan), 2)
        self.assertEqual(access.writes, [('move','2','A'), ('read','1',False)])

    def test_open_ticket_in_action_never_auto_reads_older_mails(self):
        access = FakeAccess([mail(1), mail(4), mail(5, subject='[JIRA] XYZ-9')],
                            [mail(3,'A',unread=False)])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts(assigned=True)),
                        outlook_factory=lambda: access)
        plan = pilot.analyze('ABC-123')
        self.assertEqual(plan.operation, 'none')
        self.assertEqual(w.manual_read('ABC-123', plan.facts, access.jira_rows, access.action_rows).operation, 'read_jira')
        self.assertEqual(access.writes, [])

    def test_read_action_mail_is_treated_and_manual_read_touches_only_jira(self):
        access = FakeAccess([mail(i) for i in range(1, 7)], [mail(7, 'A', unread=False)])
        class Client:
            def facts(self, key, full=False):
                return facts(assigned=False, mentioned=True)
            def facts_many(self, keys, full=False):
                return {key:self.facts(key, full) for key in keys}, {}
        pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda: access)
        view = pilot.analyze_all()
        self.assertEqual(view.plans[0].operation, 'none')
        page = w.table_page(view, 'n', 'c', '').decode()
        self.assertIn('data-kind="done"', page)
        self.assertNotIn('name="ticket" value="ABC-123" aria-label="Sélectionner ABC-123" checked', page)
        review = pilot.review_selection(view, ['ABC-123'], 'read')
        self.assertEqual(review.plans[0].operation, 'read_jira')
        self.assertEqual(pilot.apply_selection(review), (1, 6))
        self.assertEqual({row[1] for row in access.writes}, {str(i) for i in range(1, 7)})
        self.assertTrue(all(row[0] == 'read' for row in access.writes))
        self.assertEqual(pilot.undo(), 6)
        self.assertEqual([access.get(mail(i)).UnRead for i in range(1, 7)], [True]*6)

    def test_undo_move_and_read_refuses_changed_mail(self):
        access = FakeAccess([mail(1), mail(2)])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts(assigned=True)),
                        outlook_factory=lambda: access)
        self.assertEqual(pilot.apply(pilot.analyze('ABC-123')), 2)
        access.get(mail(1)).record = w.replace(access.get(mail(1)).record, subject='Modifié ailleurs')
        with self.assertRaises(SafetyError):
            pilot.undo()
        self.assertEqual(access.writes[:2], [('move','2','A'), ('read','1',False)])
        self.assertEqual(len(access.writes), 2)
        self.assertEqual(pilot.undo_journal, [])
        access = FakeAccess([mail(1), mail(2)])
        pilot = w.Pilot(jira_factory=lambda: SimpleNamespace(facts=lambda key: facts(assigned=True)),
                        outlook_factory=lambda: access)
        pilot.apply(pilot.analyze('ABC-123'))
        self.assertEqual(pilot.undo(), 2)
        self.assertEqual(access.get(mail(2)).Parent.EntryID, 'J')
        self.assertTrue(access.get(mail(1)).UnRead)

    def test_refresh_one_reads_only_requested_ticket(self):
        access = FakeAccess([mail(1), mail(2, subject='[JIRA] XYZ-9')])
        calls = []
        class Client:
            def facts(self, key, full=False):
                calls.append((key, full))
                return w.JiraFacts(key, 'Ouverte', False, False, key, components=('Comptabilité',))
            def facts_many(self, keys, full=False):
                calls.append(('all', full))
                return {key:self.facts(key, full) for key in keys}, {}
        pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda: access)
        view = pilot.analyze_all()
        calls.clear()
        scans_before = access.scans
        other_before = next(p for p in view.plans if p.facts.key == 'XYZ-9')
        refreshed = pilot.refresh_one(view, 'ABC-123')
        self.assertEqual(calls, [('ABC-123', True)])
        self.assertEqual(access.ticket_scans, ['ABC-123'])
        self.assertEqual(access.scans, scans_before)
        self.assertIs(next(p for p in refreshed.plans if p.facts.key == 'XYZ-9'), other_before)
        self.assertEqual((refreshed.jira_mails, refreshed.action_mails, refreshed.jira_unread),
                         (view.jira_mails, view.action_mails, view.jira_unread))
        self.assertEqual(len(refreshed.plans), 2)
        page = w.table_page(refreshed, 'n', 'c', '').decode()
        self.assertIn('id="component-filter"', page)
        self.assertIn('data-components="Comptabilité"', page)
        self.assertLess(page.index('data-sort="key"'), page.index('data-sort="component"'))

    def test_outlook_refresh_uses_targeted_subject_filter_in_both_folders(self):
        access = object.__new__(w.WebOutlookAccess)
        access.jira = SimpleNamespace(EntryID='J')
        access.action = SimpleNamespace(EntryID='A')
        calls = []
        def scan(folder, query):
            calls.append((folder.EntryID, query))
            return []
        access.scan = scan
        self.assertEqual(access.scan_ticket('ABC-123'), ([], []))
        self.assertEqual(calls, [('J', '@SQL=("urn:schemas:httpmail:subject" LIKE \'%ABC-123%\')'),
                                 ('A', '@SQL=("urn:schemas:httpmail:subject" LIKE \'%ABC-123%\')')])

    def test_settings_token_is_masked_and_alias_is_used(self):
        with tempfile.TemporaryDirectory() as directory:
            env = Path(directory)/'jira_api.env'
            env.write_text('JIRA_BASE_URL=https://jira.example.invalid\nJIRA_TOKEN=old_secret\n'
                           'JIRA_MENTION_NAME = "Nom déjà présent"\n', encoding='utf-8')
            self.assertEqual(w.read_mention_name(env), 'Nom déjà présent')
            w.save_settings(env, 'Fréd Test', '')
            self.assertEqual(w.read_env(env)[1], 'old_secret')
            self.assertEqual(w.read_mention_name(env), 'Fréd Test')
            self.assertTrue(w.mention_in_body('@Fréd Test', ME, w.read_mention_name(env)))
            page = w.table_page(w.GlobalPreview((), {}, 0, 0, 0, 0, 0, 0, 0), 'n', 'c', '', mention_name=w.read_mention_name(env)).decode()
            self.assertIn('type="password"', page)
            self.assertIn('Clé API actuelle : configurée.', page)
            self.assertIn('value="Fréd Test"', page)
            self.assertNotIn('old_secret', page)
            w.save_settings(env, 'Fréd Test', 'new_secret')
            self.assertEqual(w.read_env(env)[1], 'new_secret')

    def test_http_settings_and_single_ticket_refresh(self):
        with tempfile.TemporaryDirectory() as directory:
            env = Path(directory)/'jira_api.env'
            env.write_text('JIRA_BASE_URL=https://jira.example.invalid\nJIRA_TOKEN=old_secret\n', encoding='utf-8')
            access = FakeAccess([mail(1)])
            calls = []
            class Client:
                url = 'https://jira.example.invalid'
                def facts(self, key, full=False):
                    calls.append((key, full))
                    return w.JiraFacts(key, 'Ouverte', False, False, key)
                def facts_many(self, keys, full=False):
                    return {key:self.facts(key, full) for key in keys}, {}
            class Local(w.Handler):
                pass
            Local.pilot = w.Pilot(jira_factory=Client, outlook_factory=lambda: access, env_path=env)
            Local.pending, Local.overview, Local.csrf = None, None, 'csrf-test'
            server = HTTPServer(('127.0.0.1', 0), Local)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                base = f'http://127.0.0.1:{server.server_port}'
                with urlopen(base+'/') as response:
                    page = response.read().decode()
                self.assertIn('aria-label="Paramètres"', page)
                self.assertIn('Clé API actuelle : configurée.', page)
                self.assertIn('Nom @ personnalisé non configuré.', page)
                self.assertNotIn('old_secret', page)
                calls.clear()
                nonce = Local.overview[0]
                data = f'csrf=csrf-test&nonce={nonce}&ticket=ABC-123'.encode()
                with urlopen(Request(base+'/refresh', data=data, method='POST')) as response:
                    self.assertIn('Vue globale', response.read().decode())
                self.assertEqual(calls, [('ABC-123', True)])
                data = b'csrf=csrf-test&mention_name=Fred+Test&new_token=new_secret'
                with urlopen(Request(base+'/settings', data=data, method='POST')) as response:
                    page = response.read().decode()
                self.assertEqual(w.read_env(env)[1], 'new_secret')
                self.assertEqual(w.read_mention_name(env), 'Fred Test')
                self.assertIn('value="Fred Test"', page)
                self.assertNotIn('new_secret', page)
            finally:
                server.shutdown();server.server_close();thread.join()

    def test_missing_key_is_shown_in_app_and_can_be_added(self):
        with tempfile.TemporaryDirectory() as directory:
            env = Path(directory)/'jira_api.env'
            env.write_text('JIRA_BASE_URL=https://jira.example.invalid\n', encoding='utf-8')
            access = FakeAccess([mail(1)])
            class Client:
                url = 'https://jira.example.invalid'
                _me = ME
                def facts(self, key, full=False):
                    return facts('Ouverte')
                def facts_many(self, keys, full=False):
                    return {key:self.facts(key, full) for key in keys}, {}
            def factory():
                w.read_env(env)
                return Client()
            class Local(w.Handler):
                pass
            Local.pilot = w.Pilot(jira_factory=factory, outlook_factory=lambda: access, env_path=env)
            Local.pending, Local.overview, Local.csrf = None, None, 'csrf-test'
            server = HTTPServer(('127.0.0.1', 0), Local)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                from urllib.error import HTTPError
                base = f'http://127.0.0.1:{server.server_port}'
                with self.assertRaises(HTTPError) as error:
                    urlopen(base+'/')
                page = error.exception.read().decode()
                self.assertIn('Clé API Jira non configurée', page)
                self.assertIn('Clé API : non configurée', page)
                self.assertIn('aria-label="Paramètres"', page)
                data = b'csrf=csrf-test&mention_name=Fred+Test&new_token=added_secret'
                with urlopen(Request(base+'/settings', data=data, method='POST')) as response:
                    page = response.read().decode()
                self.assertIn('Vue globale', page)
                self.assertIn('value="Fred Test"', page)
                self.assertIn('Clé API actuelle : configurée.', page)
                self.assertNotIn('added_secret', page)
            finally:
                server.shutdown();server.server_close();thread.join()

    def test_existing_outlook_config_starts_with_missing_key(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            (base/'jira_api.env').write_text('JIRA_BASE_URL=https://jira.example.invalid\n', encoding='utf-8')
            (base/'jira_outlook_config.json').write_text('{}', encoding='utf-8')
            with patch.object(w, 'BASE', base), patch.object(w.Config, 'load'):
                env, config = w.choose_files()
            self.assertEqual(env, base/'jira_api.env')
            self.assertEqual(config, base/'jira_outlook_config.json')

    def test_settings_show_jira_name_and_refresh_uses_icon(self):
        f = w.JiraFacts('ABC-123', 'Ouverte', False, False, 'fingerprint')
        view = w.GlobalPreview((w.propose('ABC-123', f, [mail(1)], []),), {}, 1, 0, 1, 0, 0, 0, 0)
        page = w.table_page(view, 'n', 'c', '', jira_name='Frédéric "Fred"').decode()
        self.assertIn('value="Frédéric &quot;Fred&quot;"', page)
        self.assertIn('Nom @ personnalisé non configuré.', page)
        self.assertIn('class="quiet refresh-button"', page)
        self.assertIn('aria-label="Mettre à jour ABC-123"', page)
        self.assertIn('<svg aria-hidden="true"', page)
        self.assertNotIn('>Màj</button>', page)

    def test_global_http_selection_review_and_confirmation(self):
        access = FakeAccess([mail(1)])
        class Client:
            url = 'https://jira.example.invalid'
            def facts(self, key, full=False):
                return w.JiraFacts(key, 'Fermée', False, False, key, 'Titre du ticket', ('27R03',))
            def facts_many(self, keys, full=False):
                return {k:self.facts(k, full) for k in keys}, {}
        class Local(w.Handler):
            pass
        Local.pilot, Local.pending, Local.overview, Local.csrf = w.Pilot(jira_factory=Client, outlook_factory=lambda:access), None, None, 'csrf-test'
        server = HTTPServer(('127.0.0.1',0),Local)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            base = f'http://127.0.0.1:{server.server_port}'
            with urlopen(Request(base+'/all', data=b'', method='POST')) as response:
                page = response.read().decode()
            self.assertIn('ABC-123</a>', page)
            self.assertIn('Titre du ticket', page)
            self.assertIn('27R03', page)
            self.assertIn('Jira · non lus', page)
            nonce = Local.overview[0]
            payload = f'nonce={nonce}&csrf=csrf-test&ticket=ABC-123&mode=read'.encode()
            with urlopen(Request(base+'/review', data=payload, method='POST')) as response:
                self.assertIn('dossier Jira uniquement', response.read().decode())
            self.assertEqual(access.writes, [])
            confirm = f'nonce={Local.pending[0]}&csrf=csrf-test'.encode()
            with urlopen(Request(base+'/apply', data=confirm, method='POST')) as response:
                self.assertIn('1 opération(s) effectuée(s)', response.read().decode())
            self.assertEqual(len(access.writes),1)
            scans_before = access.scans
            with urlopen(base+'/table') as response:
                page = response.read().decode()
            self.assertEqual(access.scans, scans_before)
            self.assertIn('Tableau conservé sans nouvelle analyse',page)
            self.assertIn('Traité · actualiser',page)
            self.assertIn('Marquer comme lu · vérifier',page)
            self.assertIn('Tout sélectionner',page)
            self.assertIn('Tout désélectionner',page)
            self.assertIn('data-sort="category"',page)
            self.assertIn('data-sort="status"',page)
            self.assertNotIn('id="select-version"',page)
            self.assertNotIn('id="clear-all"',page)
            self.assertIn('data-sort="version"',page)
            table_start = page.index('<table class="issues">')
            form_start = page.index('<form id="selection"')
            form_end = page.index('</form>', form_start)
            for control in ('id="select-visible"', 'id="clear-visible"',
                            'name="mode" value="automatic"', 'name="mode" value="read"',
                            'href="/analyze">Nouvelle analyse'):
                self.assertLess(form_start, page.index(control))
                self.assertLess(page.index(control), table_start)
            self.assertLess(table_start, form_end)
            self.assertIsNotNone(Local.overview)
            with urlopen(base+'/review-page') as response:
                self.assertIn('Tableau conservé sans nouvelle analyse', response.read().decode())
            self.assertEqual(access.scans, scans_before)
            payload = f'nonce={nonce}&csrf=csrf-test&ticket=ABC-123&mode=read'.encode()
            from urllib.error import HTTPError
            with self.assertRaises(HTTPError) as error:
                urlopen(Request(base+'/review', data=payload, method='POST'))
            self.assertEqual(error.exception.code,400)
        finally:
            server.shutdown();server.server_close();thread.join()

    def test_category_and_jira_status_are_separate_columns(self):
        f = w.JiraFacts('ABC-123', 'Résolue', False, False, 'snapshot', 'Exemple', ('27R03',), True)
        p = w.propose(f.key, f, [mail(1)], [])
        self.assertEqual(p.operation, 'none')
        view = w.GlobalPreview((p,), {}, 1, 0, 1, 0, 0, 0, 0)
        page = w.table_page(view, 'nonce', 'csrf', '').decode()
        self.assertIn('data-category="Sans action automatique" data-status="Résolue"', page)
        self.assertIn('<span class="badge other">Sans action automatique</span></td><td>Résolue</td>', page)
        self.assertIn('data-sort="category"', page)
        self.assertIn('data-sort="status"', page)
        self.assertIn('<option value="other">Sans action automatique</option>', page)

    def test_first_run_creates_outlook_config_from_folder_choice(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            (base/'jira_api.env').write_text('JIRA_BASE_URL=https://jira.example.invalid\nJIRA_TOKEN=sample\n')
            child = SimpleNamespace(Name='À traiter', EntryID='A')
            children = SimpleNamespace(Count=1, Item=lambda n: child)
            folder = SimpleNamespace(Name='Jira', EntryID='J', StoreID='S', FolderPath='\\\\Compte\\Jira', Folders=children)
            ns = SimpleNamespace(PickFolder=lambda: folder)
            winclient = SimpleNamespace(Dispatch=lambda name: SimpleNamespace(GetNamespace=lambda _: ns))
            root = SimpleNamespace(withdraw=lambda:None, destroy=lambda:None)
            gui = SimpleNamespace(Tk=lambda:root, filedialog=SimpleNamespace(),
                                  messagebox=SimpleNamespace(askyesnocancel=lambda *a,**k:False,
                                                             showinfo=lambda *a,**k:None),
                                  simpledialog=SimpleNamespace())
            with patch.object(w, 'BASE', base), patch.object(w, 'JiraClient', return_value=SimpleNamespace(get=lambda path:ME)), \
                 patch.dict(sys.modules, {'tkinter':gui, 'win32com':SimpleNamespace(client=winclient), 'win32com.client':winclient}):
                env, config = w.choose_files()
            self.assertEqual(env, base/'jira_api.env')
            self.assertEqual(config, base/'jira_outlook_config.json')
            loaded = w.Config.load(config)
            self.assertEqual((loaded.user_name,loaded.jira_name,loaded.action_name),
                             (ME['displayName'],'Jira','À traiter'))
            self.assertEqual(loaded.entry_id, 'J')

    def test_first_run_can_create_jira_credentials_and_choose_existing_json(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            external = base/'ancien'
            external.mkdir()
            config = external/'jira_outlook_config.json'
            w.Config().save(config)
            decisions = iter((False, True))
            responses = iter(('https://jira.example.invalid', 'personal-token'))
            root = SimpleNamespace(withdraw=lambda:None,destroy=lambda:None)
            gui = SimpleNamespace(Tk=lambda:root,
                                  filedialog=SimpleNamespace(askopenfilename=lambda **k:str(config)),
                                  messagebox=SimpleNamespace(askyesnocancel=lambda *a,**k:next(decisions)),
                                  simpledialog=SimpleNamespace(askstring=lambda *a,**k:next(responses)))
            with patch.object(w, 'BASE', base), patch.dict(sys.modules, {'tkinter':gui}):
                env, chosen = w.choose_files()
            self.assertEqual(chosen, config)
            self.assertEqual(w.read_env(env), ('https://jira.example.invalid', 'personal-token'))
            self.assertNotIn('personal-token', (base/'.jira_web_paths.json').read_text())


if __name__ == '__main__':
    unittest.main(verbosity=2)
