"""重新生成交付包：python build_release.py。只收录明确列出的源码文件。"""
import hashlib
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / '交付包'
OUT.mkdir(exist_ok=True)
subprocess.run([sys.executable, '-m', 'unittest', '-v'], cwd=ROOT, check=True)
subprocess.run([sys.executable, '-m', 'PyInstaller', '--onefile', '--console', '--noconfirm',
                '--name', '办公用品申领小助手', '--distpath', str(OUT), str(ROOT / 'app.py')], cwd=ROOT, check=True)
subprocess.run([str(OUT / '办公用品申领小助手.exe'), '--self-check'], cwd=OUT, check=True, timeout=90)
from app import create_app
import tempfile
import sqlite3
from contextlib import closing
with tempfile.TemporaryDirectory() as temp:
    app = create_app(Path(temp), password='temporary-build-only')
    with app.test_client() as client:
        client.get('/')
        with client.session_transaction() as session:
            session['admin'] = True
            with closing(sqlite3.connect(Path(temp) / 'office.db')) as db:
                session['admin_generation'] = db.execute("SELECT value FROM settings WHERE key='admin_generation'").fetchone()[0]
        response = client.get('/admin/template')
        assert response.status_code == 200
        (OUT / 'Excel导入模板.xlsx').write_bytes(response.data)
source = OUT / '源码'
source.mkdir(exist_ok=True)
for name in ['app.py', 'test_app.py', 'requirements.txt', 'build_release.py', 'README.md', '启动.cmd', '.gitignore']:
    shutil.copy2(ROOT / name, source / name)
for name in ['使用说明.md', '同事操作说明.md', '人机协作工程记录.md', '交付验证记录.md']:
    shutil.copy2(ROOT / name, OUT / name)
exe = OUT / '办公用品申领小助手.exe'
(OUT / 'SHA256.txt').write_text(hashlib.sha256(exe.read_bytes()).hexdigest()+'  '+exe.name+'\n', encoding='utf-8')
print('交付包已生成：'+str(OUT))
