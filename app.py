"""办公用品申领：独立数据库、简单网页、内网运行。"""
import getpass
import io
import logging
import re
import secrets
import sqlite3
import sys
import threading
import zipfile
from contextlib import contextmanager, closing
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from flask import Flask, abort, flash, redirect, render_template_string, request, send_file, session
from openpyxl import Workbook, load_workbook
from werkzeug.exceptions import HTTPException
from werkzeug.security import check_password_hash, generate_password_hash

TZ = timezone(timedelta(hours=8))
BASE = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent


def batch_at(moment):
    d = moment.astimezone(TZ).date()
    if d.day <= 9:
        return d.replace(day=9).isoformat()
    if d.day <= 24:
        return d.replace(day=24).isoformat()
    return ((d.replace(day=28) + timedelta(days=4)).replace(day=9)).isoformat()


def end(key):
    try:
        d = date.fromisoformat(key)
        if d.day not in (9, 24) or d.isoformat() != key:
            raise ValueError()
        return datetime.combine(d + timedelta(days=1), datetime.min.time(), TZ)
    except (TypeError, ValueError):
        raise ValueError('批次请选择每月 9 日或 24 日的截单日期。') from None


def count(value):
    s = str(value)
    if not s.isascii() or not s.isdecimal() or not 1 <= int(s) <= 99999:
        raise ValueError('数量请输入 1 到 99999 的整数。')
    return int(s)


def item_order(item):
    return tuple((1, int(part)) if part.isascii() and part.isdecimal() else (0, part.casefold())
                 for part in re.split(r'([0-9]+)', item['code'])) + ((2, item['code']),)


def field(value, label, limit=100, optional=False):
    s = str(value or '').strip()
    if (not optional and not s) or len(s) > limit:
        raise ValueError(f'{label}填写有误：请填写不超过 {limit} 个字的内容。')
    return s


def create_app(data_dir=None, password=None, clock=None):
    folder = Path(data_dir) if data_dir is not None else BASE / 'data'
    folder.mkdir(parents=True, exist_ok=True)
    backups = folder / 'backups'
    backups.mkdir(exist_ok=True)
    now = clock or (lambda: datetime.now(TZ))
    app = Flask(__name__)
    app.config.update(MAX_CONTENT_LENGTH=2*1024*1024, SESSION_COOKIE_HTTPONLY=True,
                      SESSION_COOKIE_SAMESITE='Lax', PERMANENT_SESSION_LIFETIME=timedelta(days=365))
    mutex = threading.RLock()

    @contextmanager
    def db_read():
        db = sqlite3.connect(folder / 'office.db', timeout=30)
        db.row_factory = sqlite3.Row
        db.execute('PRAGMA foreign_keys=ON')
        try:
            yield db
            db.commit()
        except BaseException:
            db.rollback()
            raise
        finally:
            db.close()

    with db_read() as db:
        db.execute('PRAGMA journal_mode=WAL')
        db.executescript('''
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS people(id INTEGER PRIMARY KEY,employee_no TEXT UNIQUE NOT NULL,name TEXT NOT NULL,department TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY,code TEXT UNIQUE NOT NULL,name TEXT NOT NULL,spec TEXT NOT NULL,unit TEXT NOT NULL,active INTEGER NOT NULL DEFAULT 1);
        CREATE TABLE IF NOT EXISTS requests(id INTEGER PRIMARY KEY,person_id INTEGER REFERENCES people(id),batch TEXT NOT NULL,item_id INTEGER REFERENCES items(id),code TEXT,name TEXT,spec TEXT,unit TEXT,quantity INTEGER NOT NULL CHECK(quantity BETWEEN 1 AND 99999),note TEXT NOT NULL,status TEXT NOT NULL CHECK(status IN ('申领中','可领取')),supplement INTEGER NOT NULL DEFAULT 0);
        CREATE UNIQUE INDEX IF NOT EXISTS pending_unique ON requests(person_id,batch,item_id) WHERE status='申领中';
        CREATE TABLE IF NOT EXISTS audits(id INTEGER PRIMARY KEY,time TEXT,actor TEXT,action TEXT,detail TEXT);
        ''')
        db.execute('INSERT OR IGNORE INTO settings VALUES(?,?)', ('secret', secrets.token_hex(32)))
        db.execute('INSERT OR IGNORE INTO settings VALUES(?,?)', ('admin_generation', secrets.token_hex(24)))
        if password is not None and not db.execute("SELECT 1 FROM settings WHERE key='password'").fetchone():
            if len(password) < 8:
                raise ValueError('密码至少 8 位。')
            db.execute('INSERT INTO settings VALUES(?,?)', ('password', generate_password_hash(password)))
        app.secret_key = db.execute("SELECT value FROM settings WHERE key='secret'").fetchone()[0]

    def backup(force=False):
        target = backups / ('daily-'+now().date().isoformat()+'.db')
        if force:
            target = backups / ('before-'+now().strftime('%Y%m%d%H%M%S')+secrets.token_hex(4)+'.db')
        if target.exists():
            return
        temp = target.with_suffix('.tmp')
        try:
            with db_read() as source, closing(sqlite3.connect(temp)) as destination:
                source.backup(destination)
                destination.commit()
            temp.replace(target)
            for old in sorted(backups.glob('*.db'), key=lambda f: f.stat().st_mtime_ns, reverse=True)[30:]:
                old.unlink()
        finally:
            temp.unlink(missing_ok=True)

    @contextmanager
    def write(force=False):
        with mutex:
            backup(force)
            with db_read() as db:
                db.execute('BEGIN IMMEDIATE')
                yield db

    def audit(db, action, detail):
        db.execute('INSERT INTO audits(time,actor,action,detail) VALUES(?,?,?,?)',
                   (now().isoformat(), '管理员' if session.get('admin') else str(session.get('person', '访客')), action, str(detail)))

    def batch():
        key = request.values.get('batch', batch_at(now()))
        end(key)
        return key

    def person(db):
        p = db.execute('SELECT * FROM people WHERE id=?', (session.get('person'),)).fetchone()
        if not p:
            raise ValueError('请先填写姓名、工号和部门。')
        return p

    @app.before_request
    def protect():
        session.setdefault('csrf', secrets.token_hex(24))
        if session.get('admin'):
            with db_read() as db:
                generation = db.execute("SELECT value FROM settings WHERE key='admin_generation'").fetchone()[0]
            if session.get('admin_generation') != generation:
                session.pop('admin', None)
        if request.path.startswith('/admin') and request.path != '/admin/login' and not session.get('admin'):
            if request.path == '/admin' and request.method == 'GET':
                return redirect('/admin/login')
            abort(403)
        if request.method == 'POST' and not secrets.compare_digest(session['csrf'], str(request.form.get('csrf', ''))):
            abort(400)

    @app.after_request
    def headers(response):
        response.headers.update({'Cache-Control': 'no-store', 'X-Frame-Options': 'DENY', 'X-Content-Type-Options': 'nosniff',
                                 'Content-Security-Policy': "default-src 'self'; style-src 'self' 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'"})
        return response

    def page(view, **values):
        return render_template_string(PAGE, view=view, **values)

    @app.errorhandler(Exception)
    def errors(error):
        if isinstance(error, ValueError):
            message, code = str(error), 400
        elif isinstance(error, HTTPException):
            code = error.code
            message = {400: '页面已过期，请刷新后重新操作。', 403: '没有操作权限，请登录管理员。', 404: '记录或页面不存在。', 413: '文件超过 2 MB，请拆分后导入。'}.get(code, '操作方式不正确，请返回页面重试。')
        else:
            code, message = 500, '操作未完成，数据未保存。请稍后重试，仍失败请联系助理检查磁盘和目录权限。'
            app.logger.exception('程序操作失败')
        return page('error', error=message), code

    @app.get('/')
    def home():
        with db_read() as db:
            p = db.execute('SELECT * FROM people WHERE id=?', (session.get('person'),)).fetchone()
            rows = db.execute('SELECT * FROM requests WHERE person_id=? ORDER BY batch DESC,id DESC', (p['id'],)).fetchall() if p else []
            items = sorted(db.execute('SELECT * FROM items WHERE active=1').fetchall(), key=item_order)
        return page('home', person=p, rows=rows, items=items, batch=batch_at(now()),
                    reason=lambda r: '已经可领取，请到助理工位拿' if r['status']=='可领取' else ('本批次已截单，请联系助理修改' if now()>=end(r['batch']) else ''))

    @app.post('/identify')
    def identify():
        number = field(request.form.get('employee_no'), '工号', 40)
        name = field(request.form.get('name'), '姓名', 40)
        department = field(request.form.get('department'), '部门', 80)
        with write() as db:
            p = db.execute('SELECT * FROM people WHERE employee_no=?', (number,)).fetchone()
            if p and (p['name']!=name or p['department']!=department):
                raise ValueError('此工号已登记，但姓名或部门不一致，请联系助理核对。')
            pid = p['id'] if p else db.execute('INSERT INTO people(employee_no,name,department) VALUES(?,?,?)', (number,name,department)).lastrowid
            session['person'] = pid
            session.permanent = True
            audit(db, '登记身份', number)
        return redirect('/')

    @app.post('/logout')
    def logout():
        session.clear()
        return redirect('/')

    def add(db, pid, key, item_id, amount, note, late=False):
        item = db.execute('SELECT * FROM items WHERE id=? AND active=1', (item_id,)).fetchone()
        if not item:
            raise ValueError('物品已下架或不存在，请刷新目录。')
        old = db.execute("SELECT * FROM requests WHERE person_id=? AND batch=? AND item_id=? AND status='申领中'", (pid,key,item_id)).fetchone()
        if old:
            notes = '\n'.join(x for x in [old['note'],note] if x)
            if len(notes)>2000:
                raise ValueError('累计备注太长，请先整理备注。')
            db.execute('UPDATE requests SET quantity=?,note=?,supplement=MAX(supplement,?) WHERE id=?', (count(old['quantity']+amount),notes,int(late),old['id']))
        else:
            db.execute('INSERT INTO requests(person_id,batch,item_id,code,name,spec,unit,quantity,note,status,supplement) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                       (pid,key,item_id,item['code'],item['name'],item['spec'],item['unit'],amount,note,'申领中',int(late)))
        audit(db, '补录需求' if late else '提交需求', f'人员 {pid}；批次 {key}；物品 {item_id}；增加 {amount}；备注 {note}')

    @app.post('/request')
    def submit():
        key = batch()
        with write() as db:
            p = person(db)
            if key != batch_at(now()):
                raise ValueError(f'原批次已截单或不是当前批次，请刷新后提交。下次截单：{batch_at(now())} 24:00。')
            add(db,p['id'],key,request.form.get('item_id'),count(request.form.get('quantity')),field(request.form.get('note'),'备注',500,True))
        flash('需求已提交，状态：申领中。重复物品已合并数量。')
        return redirect('/')

    @app.post('/request/<int:rid>/<action>')
    def edit(rid,action):
        if action not in ('edit','delete'):
            abort(404)
        with write() as db:
            r = db.execute('SELECT * FROM requests WHERE id=?',(rid,)).fetchone()
            if not r:
                abort(404)
            if not session.get('admin'):
                if person(db)['id'] != r['person_id']:
                    abort(403)
                if r['status']!='申领中' or now()>=end(r['batch']):
                    raise ValueError('记录已截单或已经可领取，请联系助理修改。')
            if action=='delete':
                if request.form.get('confirm') != '1':
                    raise ValueError('请先勾选“确认删除”，再点击删除按钮。')
                db.execute('DELETE FROM requests WHERE id=?',(rid,))
            else:
                amount = count(request.form.get('quantity'))
                note = field(request.form.get('note'),'备注',2000,True)
                db.execute('UPDATE requests SET quantity=?,note=? WHERE id=?',(amount,note,rid))
            audit(db,'删除需求' if action=='delete' else '修改需求',f'原记录 {dict(r)}；新数量 {request.form.get("quantity", "")}；新备注 {request.form.get("note", "")}')
        flash('操作已保存。')
        return redirect('/admin?batch='+r['batch'] if session.get('admin') else '/')

    @app.route('/admin/login',methods=['GET','POST'])
    def login():
        if request.method=='POST':
            with write() as db:
                ip = request.remote_addr or '本机'
                failures = db.execute("SELECT COUNT(*) FROM audits WHERE action='登录失败' AND detail=? AND time>?",(ip,(now()-timedelta(minutes=5)).isoformat())).fetchone()[0]
                if failures>=5:
                    raise ValueError('密码连续输错，请 5 分钟后重试。')
                stored = db.execute("SELECT value FROM settings WHERE key='password'").fetchone()
                valid = stored and check_password_hash(stored[0],request.form.get('password',''))
                if valid:
                    session.clear()
                    session.update(admin=True,csrf=secrets.token_hex(24))
                    session['admin_generation'] = db.execute("SELECT value FROM settings WHERE key='admin_generation'").fetchone()[0]
                audit(db,'管理员登录' if valid else '登录失败',ip)
            if valid:
                return redirect('/admin')
            flash('管理员密码不正确，请重新输入。')
        return page('login')

    @app.post('/admin/password')
    def change_password():
        password = request.form.get('password', '')
        if not 8 <= len(password) <= 128 or password != request.form.get('repeat'):
            raise ValueError('新密码须为 8 至 128 位，且两次填写一致。')
        with write(True) as db:
            stored = db.execute("SELECT value FROM settings WHERE key='password'").fetchone()
            if not stored or not check_password_hash(stored[0], request.form.get('old_password', '')):
                raise ValueError('原密码不正确，密码未修改。')
            db.execute("UPDATE settings SET value=? WHERE key='password'", (generate_password_hash(password),))
            db.execute("UPDATE settings SET value=? WHERE key='admin_generation'", (secrets.token_hex(24),))
            audit(db, '修改管理员密码', '已使全部后台登录失效；未记录密码内容')
        session.clear()
        flash('密码已修改，请用新密码重新登录。')
        return redirect('/admin/login')

    @app.post('/admin/person')
    def correct_person():
        pid = request.form.get('person_id')
        number = field(request.form.get('employee_no'), '工号', 40)
        name = field(request.form.get('name'), '姓名', 40)
        department = field(request.form.get('department'), '部门', 80)
        with write() as db:
            old = db.execute('SELECT * FROM people WHERE id=?', (pid,)).fetchone()
            if not old:
                raise ValueError('人员不存在，请刷新后重新选择。')
            if db.execute('SELECT 1 FROM people WHERE employee_no=? AND id<>?', (number, pid)).fetchone():
                raise ValueError('该工号已由另一人使用，请核对，原资料未修改。')
            db.execute('UPDATE people SET employee_no=?,name=?,department=? WHERE id=?', (number, name, department, pid))
            audit(db, '纠正人员资料', f'原资料 {dict(old)}；新资料 {number} / {name} / {department}')
        flash('资料已更新，原有需求仍保留。')
        return redirect('/admin#people')

    @app.get('/admin')
    def admin():
        key = batch()
        with db_read() as db:
            batches = sorted({r[0] for r in db.execute('SELECT DISTINCT batch FROM requests')} | {batch_at(now()),key},reverse=True)
            sql = 'SELECT r.*,p.name person_name,p.employee_no,p.department FROM requests r JOIN people p ON p.id=r.person_id WHERE batch=?'
            args = [key]
            for name,column in [('item','r.item_id'),('person','p.id'),('status','r.status')]:
                if request.args.get(name):
                    sql+=' AND '+column+'=?'
                    args.append(request.args[name])
            rows = db.execute(sql+' ORDER BY r.id DESC',args).fetchall()
            items = sorted(db.execute('SELECT * FROM items').fetchall(), key=item_order)
            people = db.execute('SELECT * FROM people ORDER BY employee_no').fetchall()
            logs = db.execute('SELECT * FROM audits ORDER BY id DESC LIMIT 200').fetchall()
        return page('admin',batch=key,batches=batches,rows=rows,items=items,people=people,logs=logs)

    @app.post('/admin/item')
    def item():
        record = (field(request.form.get('code'),'编号',40),field(request.form.get('name'),'名称'),field(request.form.get('spec'),'规格',100,True),field(request.form.get('unit'),'单位',20),int(request.form.get('active')=='1'))
        with write() as db:
            db.execute('INSERT INTO items(code,name,spec,unit,active) VALUES(?,?,?,?,?) ON CONFLICT(code) DO UPDATE SET name=excluded.name,spec=excluded.spec,unit=excluded.unit,active=excluded.active',record)
            audit(db,'维护物品目录',record)
        flash('目录已保存。')
        return redirect('/admin#catalog')

    @app.post('/admin/items/bulk')
    def bulk_items():
        ids = list(dict.fromkeys(request.form.getlist('ids')))
        action = request.form.get('action')
        if not ids or len(ids) > 500 or action not in ('delete', 'deactivate'):
            raise ValueError('请勾选 1 至 500 项物品，并选择批量删除或下架。')
        if request.form.get('confirm') != '1':
            raise ValueError('请先勾选确认，再执行批量操作。')
        with write(True) as db:
            rows = db.execute('SELECT * FROM items WHERE id IN ('+','.join('?' for _ in ids)+')', ids).fetchall()
            if len(rows) != len(ids):
                raise ValueError('目录已经变化，请刷新后重新勾选；此次未修改物品。')
            changed, skipped = 0, 0
            for item in rows:
                if action == 'delete' and db.execute('SELECT 1 FROM requests WHERE item_id=? LIMIT 1', (item['id'],)).fetchone():
                    skipped += 1
                    continue
                if action == 'delete':
                    db.execute('DELETE FROM items WHERE id=?', (item['id'],))
                else:
                    db.execute('UPDATE items SET active=0 WHERE id=?', (item['id'],))
                changed += 1
                audit(db, '批量删除物品' if action == 'delete' else '批量下架物品', dict(item))
        flash(f'已删除 {changed} 项；{skipped} 项已有申领记录，未删除，请使用下架。' if action == 'delete' else f'已下架 {changed} 项，历史需求保留。')
        return redirect('/admin#catalog')

    @app.post('/admin/supplement')
    def supplement():
        key = batch()
        if end(key)>end(batch_at(now())):
            raise ValueError('不能向未来批次补录。')
        with write() as db:
            p = db.execute('SELECT id FROM people WHERE employee_no=?',(request.form.get('employee_no'),)).fetchone()
            if not p:
                raise ValueError('请先让同事登记身份，再按其工号补录。')
            add(db,p[0],key,request.form.get('item_id'),count(request.form.get('quantity')),field(request.form.get('note'),'备注',500,True),now()>=end(key))
        flash('记录已保存，截单后新增的需求已标记补录。')
        return redirect('/admin?batch='+key)

    @app.post('/admin/status')
    def status():
        key, value = batch(), request.form.get('status')
        if value not in ('申领中','可领取'):
            raise ValueError('状态只能是申领中或可领取。')
        with write(True) as db:
            if request.form.get('all')=='1':
                if value!='可领取':
                    raise ValueError('整批操作仅支持改为可领取。')
                rows = db.execute('SELECT * FROM requests WHERE batch=?',(key,)).fetchall()
            else:
                ids = request.form.getlist('ids')
                if not ids or len(ids)>500:
                    raise ValueError('请勾选 1 至 500 条记录。')
                rows = db.execute('SELECT * FROM requests WHERE batch=? AND id IN ('+','.join('?' for _ in ids)+')',[key]+ids).fetchall()
                if len(rows)!=len(set(ids)):
                    raise ValueError('记录已变化或不属于该批次，请刷新重试。')
            for r in rows:
                r = db.execute('SELECT * FROM requests WHERE id=?', (r['id'],)).fetchone()
                if not r:
                    continue
                # 可领取改回申领中时，合并已有待申领记录，保持唯一性。
                other = db.execute("SELECT * FROM requests WHERE person_id=? AND batch=? AND item_id=? AND status='申领中' AND id<>?",(r['person_id'],key,r['item_id'],r['id'])).fetchone() if value=='申领中' else None
                if other:
                    notes = field('\n'.join(x for x in (other['note'],r['note']) if x),'累计备注',2000,True)
                    db.execute('UPDATE requests SET quantity=?,note=?,supplement=MAX(supplement,?) WHERE id=?',(count(other['quantity']+r['quantity']),notes,r['supplement'],other['id']))
                    db.execute('DELETE FROM requests WHERE id=?',(r['id'],))
                else:
                    db.execute('UPDATE requests SET status=? WHERE id=?',(value,r['id']))
                audit(db,'修改状态',f'原记录 {dict(r)}；新状态 {value}')
        flash(f'已处理 {len(rows)} 条记录，状态：{value}。')
        return redirect('/admin?batch='+key)

    def excel(rows,filename):
        book = Workbook()
        sheet = book.active
        sheet.title = '物品汇总' if len(rows[0])==5 else '物品目录'
        for row in rows:
            sheet.append(row)
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value,str):
                    cell.data_type='s'
        sheet.freeze_panes='A2'
        for column in 'ABCDE':
            sheet.column_dimensions[column].width=24
        stream=io.BytesIO()
        book.save(stream)
        stream.seek(0)
        return send_file(stream,as_attachment=True,download_name=filename,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    @app.get('/admin/template')
    def template():
        return excel([['物品编号','名称','规格','单位'],['BG001','签字笔','黑色 0.5 毫米','支']],'物品目录导入模板.xlsx')

    @app.get('/admin/export')
    def export():
        key=batch()
        with write() as db:
            rows=db.execute('SELECT code,name,spec,unit,SUM(quantity) FROM requests WHERE batch=? GROUP BY code,name,spec,unit ORDER BY code',(key,)).fetchall()
            audit(db,'导出汇总',key)
        return excel([['物品编号','名称','规格','单位','数量合计']]+[list(r) for r in rows],key+'申领汇总.xlsx')

    @app.post('/admin/import')
    def import_items():
        upload=request.files.get('file')
        if not upload or not upload.filename.lower().endswith('.xlsx'):
            raise ValueError('请选择 .xlsx 格式的 Excel 文件。')
        try:
            raw=io.BytesIO(upload.read())
            with zipfile.ZipFile(raw) as archive:
                if sum(f.file_size for f in archive.infolist())>20*1024*1024:
                    raise ValueError('Excel 内容太大，请拆分后导入。')
            raw.seek(0)
            book=load_workbook(raw,read_only=True,data_only=False)
            try:
                iterator=book.active.iter_rows(values_only=True)
                if list(next(iterator,()))!=['物品编号','名称','规格','单位']:
                    raise ValueError('表头不正确，请下载模板，不要增减列。')
                records,seen=[],set()
                for number,row in enumerate(iterator,2):
                    if all(v is None for v in row):
                        continue
                    if len(records)>=5000 or len(row)!=4:
                        raise ValueError('每份最多 5000 行，只能填写模板规定的 4 列。')
                    code=field(row[0],f'第 {number} 行编号',40)
                    if code in seen:
                        raise ValueError(f'第 {number} 行编号重复，整份未导入。')
                    seen.add(code)
                    records.append((code,field(row[1],f'第 {number} 行名称'),field(row[2],f'第 {number} 行规格',100,True),field(row[3],f'第 {number} 行单位',20)))
                if not records:
                    raise ValueError('文件中没有物品。')
            finally:
                book.close()
        except ValueError:
            raise
        except Exception:
            raise ValueError('Excel 无法读取，请重新另存为 .xlsx 后再试。') from None
        with write(True) as db:
            for record in records:
                db.execute('INSERT INTO items(code,name,spec,unit) VALUES(?,?,?,?) ON CONFLICT(code) DO UPDATE SET name=excluded.name,spec=excluded.spec,unit=excluded.unit',record)
            audit(db,'导入目录',records)
        flash(f'导入成功，共 {len(records)} 条。已有下架物品不会自动重新上架。')
        return redirect('/admin#catalog')

    return app


PAGE='''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>办公用品申领小助手</title>
<style>body{font:16px/1.6 "Microsoft YaHei",sans-serif;background:#f4f6f9;color:#26354a;margin:24px}main{max-width:1200px;margin:auto}section{background:white;border:1px solid #ddd;padding:20px;margin:20px 0;border-radius:8px}h1{font-size:26px}h2{font-size:20px}input,select,textarea,button{font:inherit;padding:7px;max-width:100%;box-sizing:border-box}label{display:inline-block;margin:6px}button{background:#225cba;color:white;border:0;border-radius:4px;cursor:pointer}button:disabled{background:#ddd;color:#666;cursor:not-allowed}.tag{display:inline-block;padding:3px 9px;border-radius:5px}.pending{background:#e0eaff;color:#174b99}.ready{background:#d7f4df;color:#175d30}table{width:100%;border-collapse:collapse;font-size:14px}td,th{text-align:left;border-bottom:1px solid #ddd;padding:10px;vertical-align:top}.scroll{overflow:auto}.muted{color:#606c7b;font-size:13px}.note{white-space:pre-wrap;overflow-wrap:anywhere}summary{cursor:pointer}a{color:#225cba}.small{width:85px}textarea{width:160px}fieldset{border:0;padding:0}.employee-edit .edit-fields{display:flex;flex-direction:column;align-items:flex-start;gap:8px}.employee-edit .edit-fields label{display:flex;align-items:center;gap:10px;margin:0}.employee-edit .edit-fields input,.employee-edit .edit-fields textarea{width:180px;height:44px;min-height:44px;margin:0;resize:none;box-sizing:border-box;border:1px solid #aeb9c8;border-radius:4px}</style><main><h1>办公用品申领小助手</h1><nav><a href="/">同事首页</a> · <a href="/admin">管理员</a></nav>
{% macro token() %}<input type="hidden" name="csrf" value="{{session.csrf}}">{% endmacro %}
{% macro options(items) %}{% for i in items if i.active %}<option value="{{i.id}}">编号：{{i.code}}｜名称：{{i.name}}｜规格：{{i.spec or "—"}}｜单位：{{i.unit}}</option>{% endfor %}{% endmacro %}
{% macro edit(r,disabled=false) %}<details {% if disabled %}open{% endif %}><summary>修改 / 删除</summary><form method="post" action="/request/{{r.id}}/edit">{{token()}}<fieldset class="edit-fields" {% if disabled %}disabled{% endif %}><label>数量 <input class="small" name="quantity" type="number" min="1" max="99999" value="{{r.quantity}}" required></label><label>备注 <textarea name="note" maxlength="2000">{{r.note}}</textarea></label><button>保存修改</button></fieldset></form><form method="post" action="/request/{{r.id}}/delete">{{token()}}<label><input type="checkbox" name="confirm" value="1" required {% if disabled %}disabled{% endif %}>确认删除，无法撤回</label><button {% if disabled %}disabled{% endif %}>删除这条记录</button></form></details>{% endmacro %}
{% for msg in get_flashed_messages() %}<section role="status">{{msg}}</section>{% endfor %}
{% if view=='error' %}<section role="alert"><h2>暂时无法完成操作</h2><p>{{error}}</p><a href="/">返回同事首页</a> · <a href="/admin">返回后台</a></section>
{% elif view=='login' %}<section><h2>管理员登录</h2><form method="post">{{token()}}<label>管理员密码 <input type="password" name="password" required autocomplete="current-password"></label><button>进入后台</button></form><p>密码在服务器首次启动时设置。</p></section>
{% elif view=='home' %}<section><h2>本批次截单：{{batch}} 24:00</h2><p>每月 9 日、24 日截单，节假日不顺延。蓝色：需求已提交；绿色：可以来助理工位拿。</p></section>
{% if not person %}<section><h2>先告诉我们您是谁</h2><form method="post" action="/identify">{{token()}}<label>姓名 <input name="name" maxlength="40" required></label><label>工号 <input name="employee_no" maxlength="40" required></label><label>部门 <input name="department" maxlength="80" required></label><button>记住我并开始申领</button></form><p class="muted">本浏览器会记住身份。换电脑填写相同资料可找回记录；资料填错请联系助理。</p></section>
{% else %}<section><p>{{person.name}} · {{person.employee_no}} · {{person.department}}</p><form method="post" action="/logout">{{token()}}<button>退出 / 换个人</button></form><h2>提报需求</h2><form method="post" action="/request">{{token()}}<input type="hidden" name="batch" value="{{batch}}"><label>物品 <select name="item_id" required><option value="">请选择</option>{{options(items)}}</select></label><label>数量 <input class="small" name="quantity" type="number" min="1" max="99999" value="1" required></label><label>备注 <input name="note" maxlength="500"></label><button {% if not items %}disabled{% endif %}>提交需求</button></form>{% if not items %}<p>目录暂无物品，请联系助理添加。</p>{% endif %}</section>
<section class="employee-edit"><h2>我的需求（含历史）</h2><div class="scroll"><table><tr><th>批次截单日</th><th>物品</th><th>数量 / 备注</th><th>状态</th><th>操作</th></tr>{% for r in rows %}<tr><td>{{r.batch}}{% if r.supplement %}<br>补录{% endif %}</td><td>{{r.code}} {{r.name}}<br>{{r.spec}}</td><td>{{r.quantity}} {{r.unit}}<div class="note">{{r.note}}</div></td><td><span class="tag {{'ready' if r.status=='可领取' else 'pending'}}">{{r.status}}</span>{% if r.status=='可领取' %}<p>可以来拿，请到助理工位领取。</p>{% endif %}</td><td>{{edit(r,reason(r))}}<p class="muted">{{reason(r)}}</p></td></tr>{% else %}<tr><td colspan="5">还没有需求。</td></tr>{% endfor %}</table></div></section>{% endif %}
{% elif view=='admin' %}<section><h2>管理员后台</h2><form method="post" action="/logout">{{token()}}<button>退出管理员</button></form><p>截单前查看需求，截单后导出申领，物品回来后再改为可领取。</p><form method="get"><label>批次 <select name="batch">{% for b in batches %}<option {% if b==batch %}selected{% endif %}>{{b}}</option>{% endfor %}</select></label><label>物品 <select name="item"><option value="">全部</option>{% for i in items %}<option value="{{i.id}}" {% if request.args.get('item')==i.id|string %}selected{% endif %}>{{i.code}} {{i.name}}</option>{% endfor %}</select></label><label>人员 <select name="person"><option value="">全部</option>{% for p in people %}<option value="{{p.id}}" {% if request.args.get('person')==p.id|string %}selected{% endif %}>{{p.employee_no}} {{p.name}}</option>{% endfor %}</select></label><label>状态 <select name="status"><option value="">全部</option>{% for s in ['申领中','可领取'] %}<option {% if request.args.get('status')==s %}selected{% endif %}>{{s}}</option>{% endfor %}</select></label><button>查看</button></form><p><a href="/admin/export?batch={{batch}}">下载 {{batch}} 批次全部需求的 Excel 汇总</a>（不受页面筛选影响）</p><details><summary>整批物品已回来：全部改为可领取</summary><p>影响 {{batch}} 全批次，包括筛选后隐藏的记录。</p><form method="post" action="/admin/status">{{token()}}<input type="hidden" name="batch" value="{{batch}}"><input type="hidden" name="all" value="1"><input type="hidden" name="status" value="可领取"><button>确认整批全部可领取</button></form></details></section>
<section><h2>{{batch}} 批次需求</h2><form id="bulk" method="post" action="/admin/status">{{token()}}<input type="hidden" name="batch" value="{{batch}}"><label>勾选后改为 <select name="status"><option>可领取</option><option>申领中</option></select></label><button>保存所选记录状态</button></form><div class="scroll"><table><tr><th>选择</th><th>人员</th><th>物品</th><th>数量 / 备注</th><th>状态</th><th>操作</th></tr>{% for r in rows %}<tr><td><input type="checkbox" name="ids" value="{{r.id}}" form="bulk" aria-label="选择记录 {{r.id}}"></td><td>{{r.person_name}}<br>{{r.employee_no}}<br>{{r.department}}</td><td>{{r.code}} {{r.name}}<br>{{r.spec}}</td><td>{{r.quantity}} {{r.unit}}<div class="note">{{r.note}}</div>{% if r.supplement %}<strong>补录</strong>{% endif %}</td><td><span class="tag {{'ready' if r.status=='可领取' else 'pending'}}">{{r.status}}</span></td><td>{{edit(r)}}</td></tr>{% else %}<tr><td colspan="6">没有符合条件的记录。</td></tr>{% endfor %}</table></div></section>
<section><details><summary>管理员新增 / 补录需求</summary><p>同事先登记。截单后新增自动标记补录。</p><form method="post" action="/admin/supplement">{{token()}}<label>批次截单日 <input type="date" name="batch" value="{{batch}}" required></label><label>同事工号 <select name="employee_no" required>{% for p in people %}<option value="{{p.employee_no}}">{{p.employee_no}} {{p.name}}</option>{% endfor %}</select></label><label>物品 <select name="item_id" required>{{options(items)}}</select></label><label>数量 <input class="small" name="quantity" type="number" min="1" max="99999" value="1" required></label><label>备注 <input name="note" maxlength="500"></label><button>保存需求</button></form></details></section>
<section id="catalog"><h2>物品目录</h2><p>输入已有编号可修改物品；下架保留历史。</p><form method="post" action="/admin/item">{{token()}}<label>编号 <input name="code" maxlength="40" required></label><label>名称 <input name="name" maxlength="100" required></label><label>规格 <input name="spec" maxlength="100"></label><label>单位 <input name="unit" maxlength="20" required></label><label>状态 <select name="active"><option value="1">上架</option><option value="0">下架</option></select></label><button>新增 / 保存修改</button></form><p><a href="/admin/template">下载 Excel 导入模板</a>（编号列用文本格式，以保留开头的 0）</p><form method="post" action="/admin/import" enctype="multipart/form-data">{{token()}}<input type="file" name="file" accept=".xlsx" required><button>导入目录</button></form><form id="catalog-bulk" method="post" action="/admin/items/bulk">{{token()}}<p>勾选下方物品，再选择操作。已有申领记录的物品不能删除，可下架保留历史。</p><label>批量操作 <select name="action"><option value="deactivate">下架所选物品</option><option value="delete">删除所选物品</option></select></label><label><input type="checkbox" name="confirm" value="1" required>确认操作（删除后无法撤回）</label><button>执行批量操作</button></form><div class="scroll"><table><tr><th>选择</th><th>物品编号</th><th>物品名称</th><th>规格</th><th>单位</th><th>状态</th></tr>{% for i in items %}<tr><td><input type="checkbox" name="ids" value="{{i.id}}" form="catalog-bulk" aria-label="选择物品 {{i.code}} {{i.name}}"></td><td><strong>编号：{{i.code}}</strong></td><td>{{i.name}}</td><td>{{i.spec}}</td><td>{{i.unit}}</td><td>{{'上架' if i.active else '下架'}}</td></tr>{% endfor %}</table></div></section>
<section><details><summary>操作日志（最近 200 条，数据库保留全部）</summary><div class="scroll"><table><tr><th>北京时间</th><th>操作人</th><th>操作</th><th>详情</th></tr>{% for l in logs %}<tr><td>{{l.time}}</td><td>{{l.actor}}</td><td>{{l.action}}</td><td class="note">{{l.detail}}</td></tr>{% endfor %}</table></div></details></section>
{% endif %}
{% if view=='admin' %}
<section id="people"><details><summary>纠正同事登记资料</summary><p>选择原来登记的人，再填写正确资料。原需求继续保留。</p><form method="post" action="/admin/person">{{token()}}<label>原登记人员 <select name="person_id" required>{% for p in people %}<option value="{{p.id}}">{{p.employee_no}} {{p.name}} / {{p.department}}</option>{% endfor %}</select></label><label>正确工号 <input name="employee_no" maxlength="40" required></label><label>正确姓名 <input name="name" maxlength="40" required></label><label>正确部门 <input name="department" maxlength="80" required></label><button>保存正确资料</button></form></details></section>
<section><details><summary>修改管理员密码</summary><p>修改后所有后台都要重新登录，同事的身份不受影响。</p><form method="post" action="/admin/password">{{token()}}<label>原密码 <input type="password" name="old_password" required autocomplete="current-password"></label><label>新密码 <input type="password" name="password" minlength="8" maxlength="128" required autocomplete="new-password"></label><label>再次输入新密码 <input type="password" name="repeat" minlength="8" maxlength="128" required autocomplete="new-password"></label><button>修改密码并退出后台</button></form></details></section>
{% endif %}<footer class="muted">公司内网使用 · 数据保存在程序旁的 data 文件夹 · 阶段 3 交付版</footer></main></html>'''


def package_check():
    """在临时目录验证打包后的组件和外置数据库，不接触正式 data。"""
    import tempfile
    import urllib.request
    from waitress import create_server
    with tempfile.TemporaryDirectory(prefix='package-check-', dir=BASE) as temp:
        folder = Path(temp) / 'data'
        application = create_app(folder, password=secrets.token_urlsafe(20))
        with closing(sqlite3.connect(folder / 'office.db')) as db:
            db.execute("INSERT INTO people(employee_no,name,department) VALUES('CHECK','打包自检','临时测试')")
            db.commit()
        application = create_app(folder)
        server = create_server(application, host='127.0.0.1', port=0)
        thread = threading.Thread(target=server.run, daemon=True)
        thread.start()
        try:
            with urllib.request.urlopen('http://127.0.0.1:'+str(server.effective_port), timeout=10) as response:
                assert response.status == 200 and '办公用品申领小助手' in response.read().decode('utf-8')
            with closing(sqlite3.connect(folder / 'office.db')) as db:
                assert db.execute('SELECT COUNT(*) FROM people').fetchone()[0] == 1
            with application.test_client() as client:
                client.get('/')
                with client.session_transaction() as s:
                    s['admin'] = True
                    with closing(sqlite3.connect(folder / 'office.db')) as db:
                        s['admin_generation'] = db.execute("SELECT value FROM settings WHERE key='admin_generation'").fetchone()[0]
                response = client.get('/admin/template')
                assert response.status_code == 200
                book = load_workbook(io.BytesIO(response.data))
                assert book.active.cell(1, 1).value == '物品编号'
                book.close()
        finally:
            server.close()
            server.task_dispatcher.shutdown()
            thread.join(timeout=3)
    print('PACKAGE_CHECK_OK: 外置数据库、重新打开、网页访问、Excel 组件均通过。')


def main():
    if '--self-check' in sys.argv:
        package_check()
        return
    from waitress import serve
    folder=BASE/'data'
    folder.mkdir(exist_ok=True)
    needed=True
    if (folder/'office.db').exists():
        with closing(sqlite3.connect(folder/'office.db')) as db:
            if db.execute("SELECT 1 FROM sqlite_master WHERE name='settings'").fetchone():
                needed=not db.execute("SELECT 1 FROM settings WHERE key='password'").fetchone()
    password=None
    if needed:
        print('首次运行，请设置管理员密码。输入时不显示字符是正常的。')
        while True:
            password=getpass.getpass('密码（至少 8 位）：')
            if len(password)>=8 and password==getpass.getpass('再输入一次：'):
                break
            print('长度不足或两次不一致，请重新设置。')
    app=create_app(folder,password=password)
    print('已启动。本机浏览器打开 http://127.0.0.1:8080 。请保留此窗口。')
    print('同事访问 http://服务器内网IP:8080 ，需要公司 IT 允许内网访问。')
    print('数据目录：'+str(folder))
    serve(app,host='0.0.0.0',port=8080,threads=8)


if __name__=='__main__':
    logging.basicConfig(filename=str(BASE/'启动错误.log'),encoding='utf-8',level=logging.ERROR)
    try:
        main()
    except KeyboardInterrupt:
        print('程序已关闭，数据已保留。')
    except Exception:
        logging.exception('启动失败')
        print('启动未成功：请检查 8080 是否被占用、程序目录能否写入、组件是否安装。详细原因已记入“启动错误.log”。')
        if '--self-check' not in sys.argv and sys.stdin.isatty():
            input('按回车关闭窗口。')
        sys.exit(1)
