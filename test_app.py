import tempfile
import unittest
from contextlib import closing
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook, Workbook


class Acceptance(unittest.TestCase):
    def setUp(self):
        import app
        self.module = app
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.time = datetime.fromisoformat('2026-12-24T23:59:59+08:00')
        self.app = app.create_app(Path(self.tmp.name), password='test-password', clock=lambda: self.time)
        self.app.testing = True
        self.admin = self.app.test_client()
        self.post(self.admin, '/admin/login', password='test-password')
        self.post(self.admin, '/admin/item', code='BG001', name='签字笔', spec='黑色', unit='支', active='1')
        self.user = self.person('001')

    def post(self, client, url, **data):
        if url.endswith('/delete'):
            data.setdefault('confirm', '1')
        client.get('/')
        with client.session_transaction() as s:
            data['csrf'] = s['csrf']
        return client.post(url, data=data, follow_redirects=True)

    def person(self, number):
        c = self.app.test_client()
        self.post(c, '/identify', name='测试'+number, employee_no=number, department='质量部')
        return c

    def submit(self, client=None, **extra):
        data = dict(batch='2026-12-24', item_id='1', quantity='2', note='测试')
        data.update(extra)
        return self.post(client or self.user, '/request', **data)

    def rows(self):
        import sqlite3
        with closing(sqlite3.connect(Path(self.tmp.name) / 'office.db')) as db:
            db.row_factory = sqlite3.Row
            return db.execute('SELECT * FROM requests ORDER BY id').fetchall()

    def test_cutoff_and_new_batch(self):
        self.assertIn('需求已提交', self.submit().text)
        self.time = datetime.fromisoformat('2026-12-25T00:00:01+08:00')
        result = self.submit()
        self.assertIn('已截单', result.text)
        self.assertIn('2027-01-09', result.text)
        self.assertEqual(len(self.rows()), 1)
        self.submit(batch='2027-01-09')
        self.assertEqual(len(self.rows()), 2)

    def test_merge_status_ownership_and_delete(self):
        self.submit()
        self.submit(quantity='3')
        self.assertEqual(self.rows()[0]['quantity'], 5)
        other = self.person('002')
        self.post(other, '/request/1/delete')
        self.assertEqual(len(self.rows()), 1)
        self.post(self.admin, '/admin/status', batch='2026-12-24', ids='1', status='可领取')
        page = self.user.get('/').text
        self.assertIn('可以来拿', page)
        self.assertIn('tag ready', page)
        self.post(self.user, '/request/1/delete')
        self.assertEqual(len(self.rows()), 1)
        self.submit()
        self.assertEqual(len(self.rows()), 2)

    def test_closed_readonly_and_late_entry(self):
        self.submit()
        self.time = datetime.fromisoformat('2026-12-25T00:00:01+08:00')
        self.post(self.user, '/request/1/edit', quantity='9', note='改')
        self.post(self.user, '/request/1/delete')
        self.assertEqual(self.rows()[0]['quantity'], 2)
        self.post(self.admin, '/admin/supplement', batch='2026-12-24', employee_no='001', item_id='1', quantity='3', note='补')
        self.assertEqual(self.rows()[0]['quantity'], 5)
        self.assertEqual(self.rows()[0]['supplement'], 1)

    def test_concurrent_submission_and_persistence(self):
        a, b = self.person('003'), self.person('004')
        with ThreadPoolExecutor(2) as pool:
            results = list(pool.map(lambda c: self.submit(c), [a, b]))
        self.assertTrue(all('需求已提交' in r.text for r in results))
        self.assertEqual(sum(r['quantity'] for r in self.rows()), 4)
        again = self.module.create_app(Path(self.tmp.name), clock=lambda: self.time)
        again.testing = True
        self.assertIn('管理员', again.test_client().get('/').text)
        self.assertEqual(len(self.rows()), 2)
        self.assertTrue(list((Path(self.tmp.name) / 'backups').glob('*.db')))

    def test_excel_and_auth_and_csrf(self):
        self.submit()
        self.assertEqual(self.user.get('/admin/export?batch=2026-12-24').status_code, 403)
        self.assertEqual(self.user.post('/request', data={}).status_code, 400)
        response = self.admin.get('/admin/export?batch=2026-12-24')
        sheet = load_workbook(BytesIO(response.data)).active
        self.assertEqual(sheet.cell(2, 5).value, 2)
        book = Workbook()
        book.active.append(['物品编号', '名称', '规格', '单位'])
        book.active.append(['BG002', '本子', 'A5', '本'])
        stream = BytesIO()
        book.save(stream)
        stream.seek(0)
        result = self.post(self.admin, '/admin/import', file=(stream, '目录.xlsx'))
        self.assertIn('导入成功', result.text)
        self.assertIn('本子', self.user.get('/').text)

    def test_calendar_edges(self):
        for day, expected in [('2026-12-09', '2026-12-09'), ('2026-12-10', '2026-12-24'), ('2026-12-25', '2027-01-09'), ('2028-02-29', '2028-03-09')]:
            self.assertEqual(self.module.batch_at(datetime.fromisoformat(day+'T12:00:00+08:00')), expected)

    def test_catalog_bulk_operations_preserve_history(self):
        self.submit()
        self.post(self.admin, '/admin/item', code='2', name='本子', spec='', unit='本', active='1')
        denied = self.post(self.user, '/admin/items/bulk', ids=['1', '2'], action='deactivate', confirm='1')
        self.assertEqual(denied.status_code, 403)
        missing = self.post(self.admin, '/admin/items/bulk', ids=['2'], action='delete')
        self.assertEqual(missing.status_code, 400)
        response = self.post(self.admin, '/admin/items/bulk', ids=['1', '2'], action='deactivate', confirm='1')
        self.assertIn('已下架 2 项', response.text)
        self.assertNotIn('编号：2｜名称：本子', self.user.get('/').text)
        response = self.post(self.admin, '/admin/items/bulk', ids=['1', '2'], action='delete', confirm='1')
        self.assertIn('已删除 1 项', response.text)
        self.assertIn('已有申领记录', response.text)
        self.assertEqual(len(self.rows()), 1)
        self.assertIn('签字笔', self.user.get('/').text)
        self.assertEqual(self.post(self.admin, '/admin/items/bulk', ids=['1', '999'], action='delete', confirm='1').status_code, 400)

    def test_catalog_natural_order_and_clear_labels(self):
        for code in ['10', '2', '1', 'BG10', 'BG2']:
            self.post(self.admin, '/admin/item', code=code, name='0.5mm红色水笔', spec='', unit='支', active='1')
        page = self.user.get('/').text
        labels = [f'编号：{c}｜名称：0.5mm红色水笔' for c in ['1', '2', '10', 'BG2', 'BG10']]
        positions = [page.index(label) for label in labels]
        self.assertEqual(positions, sorted(positions))

    def test_password_change_revokes_other_admin_sessions(self):
        other = self.app.test_client()
        self.post(other, '/admin/login', password='test-password')
        bad = self.post(self.admin, '/admin/password', old_password='wrong', password='new-password', repeat='new-password')
        self.assertEqual(bad.status_code, 400)
        good = self.post(self.admin, '/admin/password', old_password='test-password', password='new-password', repeat='new-password')
        self.assertIn('密码已修改', good.text)
        self.assertEqual(other.get('/admin/export').status_code, 403)
        self.post(self.admin, '/admin/login', password='test-password')
        self.assertEqual(self.admin.get('/admin/export').status_code, 403)
        self.post(self.admin, '/admin/login', password='new-password')
        self.assertEqual(self.admin.get('/admin').status_code, 200)

    def test_correct_identity_and_confirm_delete(self):
        self.submit()
        denied = self.post(self.user, '/admin/person', person_id='1', employee_no='001', name='新姓名', department='新部门')
        self.assertEqual(denied.status_code, 403)
        response = self.post(self.admin, '/admin/person', person_id='1', employee_no='001', name='新姓名', department='新部门')
        self.assertIn('资料已更新', response.text)
        self.assertIn('新姓名', self.user.get('/').text)
        self.assertEqual(len(self.rows()), 1)
        with self.user.session_transaction() as s:
            token = s['csrf']
        self.assertEqual(self.user.post('/request/1/delete', data={'csrf': token}).status_code, 400)
        self.assertEqual(len(self.rows()), 1)
        self.post(self.user, '/request/1/delete')
        self.assertEqual(len(self.rows()), 0)

    def test_same_person_concurrent_and_bulk_reverse(self):
        a, b = self.person('005'), self.person('005')
        with ThreadPoolExecutor(2) as pool:
            responses = list(pool.map(lambda c: self.submit(c), [a, b]))
        self.assertTrue(all(r.status_code == 200 for r in responses))
        self.assertEqual(len(self.rows()), 1)
        self.assertEqual(self.rows()[0]['quantity'], 4)
        self.post(self.admin, '/admin/status', batch='2026-12-24', all='1', status='可领取')
        self.submit(a)
        self.post(self.admin, '/admin/status', batch='2026-12-24', ids=['1', '2'], status='申领中')
        self.assertEqual(len(self.rows()), 1)
        self.assertEqual(self.rows()[0]['quantity'], 6)

    def test_import_failure_is_atomic_and_backup_limit(self):
        book = Workbook()
        book.active.append(['物品编号', '名称', '规格', '单位'])
        book.active.append(['NEW', '不应导入', '', '支'])
        book.active.append(['NEW', '重复编号', '', '支'])
        stream = BytesIO()
        book.save(stream)
        stream.seek(0)
        response = self.post(self.admin, '/admin/import', file=(stream, '错误.xlsx'))
        self.assertEqual(response.status_code, 400)
        self.assertNotIn('不应导入', self.user.get('/').text)
        for _ in range(32):
            self.post(self.admin, '/admin/status', batch='2026-12-24', all='1', status='可领取')
        self.assertEqual(len(list((Path(self.tmp.name) / 'backups').glob('*.db'))), 30)


if __name__ == '__main__':
    unittest.main()
