"""Обновление программы из релизов GitHub.

Установленная версия (через Inventa-Setup.exe) скачивает новый установщик и запускает его
в тихом режиме: он закрывает программу, ставит новую версию поверх и запускает её снова.
Версия без установки (просто Inventa.exe) открывает страницу релиза в браузере.
"""
import os
import re
import sys
import json
import tempfile
import ssl
import subprocess
import urllib.error
import urllib.request

REPO = 'cabbari826-jpg/bohemia-photos'
API = f'https://api.github.com/repos/{REPO}/releases/latest'
SETUP_NAME = 'Inventa-Setup.exe'
OLD_SETUP_NAME = 'BohemiaPhotos-Setup.exe'   # так установщик назывался до переименования


def current_version():
    """Версия из файла VERSION (в exe он вшит при сборке)."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    try:
        with open(os.path.join(base, 'VERSION'), encoding='utf-8') as f:
            return f.read().strip()
    except OSError:
        return '0.0.0'


def parse(v):
    return tuple(int(x) for x in re.findall(r'\d+', str(v))[:3]) or (0,)


def is_installed():
    """Программа поставлена установщиком (рядом лежит деинсталлятор Inno Setup)."""
    if not getattr(sys, 'frozen', False):
        return False
    folder = os.path.dirname(sys.executable)
    return any(f.lower().startswith('unins') and f.lower().endswith('.exe') for f in os.listdir(folder))


# ---------------------------------------------------------------- сеть
def ssl_context():
    """Проверка сертификатов через хранилище Windows (как у браузера), а не через список OpenSSL.
    Без этого на части компьютеров GitHub не открывался: «CERTIFICATE_VERIFY_FAILED, unable to get
    issuer certificate» — когда антивирус или прокси подменяет сертификат своим (его корень есть только
    в хранилище Windows) или когда OpenSSL не может сам докачать промежуточный сертификат."""
    try:
        import truststore
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    except Exception:
        return ssl.create_default_context()


def _is_cert_error(e):
    r = getattr(e, 'reason', e)
    return isinstance(r, ssl.SSLError) or 'CERTIFICATE' in str(e).upper()


def _powershell_get(url, dest, timeout):
    """Запасной путь на Windows: скачать средствами самой Windows (PowerShell), сертификаты проверяются
    так же строго."""
    if not sys.platform.startswith('win'):
        raise RuntimeError('нет PowerShell')
    cmd = ("$ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol="
           "[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing "
           f"-Headers @{{'User-Agent'='Inventa-updater'}} -Uri '{url}' -OutFile '{dest}'")
    flags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
    subprocess.run(['powershell', '-NoProfile', '-NonInteractive', '-Command', cmd], check=True,
                   timeout=timeout, creationflags=flags, capture_output=True)


def fetch(url, dest=None, timeout=15, progress=None, headers=None):
    """GET url: без dest возвращает байты, с dest пишет в файл. При ошибке сертификата — повтор через
    PowerShell. Остальные ошибки сети пробрасываются как есть."""
    req = urllib.request.Request(url, headers=dict({'User-Agent': 'Inventa-updater'}, **(headers or {})))
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as r:
            if dest is None:
                return r.read()
            total = int(r.headers.get('Content-Length') or 0)
            done = 0
            with open(dest, 'wb') as f:
                while True:
                    chunk = r.read(256 * 1024)
                    if not chunk:
                        break
                    f.write(chunk)
                    done += len(chunk)
                    if progress and total:
                        progress(done / total)
            return dest
    except (urllib.error.URLError, ssl.SSLError) as e:
        if not _is_cert_error(e) or not sys.platform.startswith('win'):
            raise
        target = dest or os.path.join(tempfile.gettempdir(), 'inventa-fetch.tmp')
        try:
            _powershell_get(url, target, max(timeout, 300 if dest else 30))
        except Exception:
            raise e
        if dest is None:
            with open(target, 'rb') as f:
                data = f.read()
            os.remove(target)
            return data
        if progress:
            progress(1.0)
        return dest


def latest(timeout=15):
    """-> dict(version, setup_url, page, notes) последнего релиза или None."""
    d = json.loads(fetch(API, timeout=timeout, headers={'Accept': 'application/vnd.github+json'}))
    assets = {a.get('name'): a['browser_download_url'] for a in d.get('assets', [])}
    setup = assets.get(SETUP_NAME) or assets.get(OLD_SETUP_NAME)
    return dict(version=d.get('tag_name', '').lstrip('v'), setup_url=setup, page=d.get('html_url'),
                notes=d.get('body') or '')


def check():
    """-> сведения о релизе, если он новее текущей версии, иначе None. Ошибки сети пробрасываются."""
    rel = latest()
    if rel and rel['version'] and parse(rel['version']) > parse(current_version()):
        return rel
    return None


def download(url, progress=None):
    """Скачивает установщик во временную папку, возвращает путь."""
    dest = os.path.join(tempfile.gettempdir(), SETUP_NAME)
    return fetch(url, dest, timeout=60, progress=progress)


def _state_dir():
    d = os.path.join(os.environ.get('LOCALAPPDATA') or tempfile.gettempdir(), 'Inventa')
    os.makedirs(d, exist_ok=True)
    return d


MARK = 'update.json'
LOG_NAME = 'Inventa-update.log'


def installer_args(log):
    return ['/SP-', '/SILENT', '/SUPPRESSMSGBOXES', '/NORESTART', '/CLOSEAPPLICATIONS', '/NOCANCEL', f'/LOG={log}']


def run_installer(path, version=''):
    """Запускает установщик тихо: он закроет программу, удалит прежнюю установку, поставит новую версию
    и запустит её. Ход установки пишется в %TEMP%\\Inventa-update.log; при следующем запуске
    программа проверит, что версия действительно сменилась (pending_result)."""
    log = os.path.join(tempfile.gettempdir(), LOG_NAME)
    args = installer_args(log)
    try:
        with open(os.path.join(_state_dir(), MARK), 'w', encoding='utf-8') as f:
            json.dump(dict(target=version, old=current_version(), log=log), f)
    except OSError:
        pass
    if sys.platform.startswith('win'):
        import ctypes
        # как двойной щелчок по файлу: отдельный процесс, не связанный с программой
        rc = ctypes.windll.shell32.ShellExecuteW(None, 'open', path,
                                                 ' '.join(f'"{a}"' if ' ' in a else a for a in args), None, 1)
        if rc > 32:
            return
    subprocess.Popen([path] + args, close_fds=True)


def pending_result():
    """После обновления: None — проверять нечего; ('ok', версия) или ('fail', версия, хвост журнала)."""
    p = os.path.join(_state_dir(), MARK)
    try:
        with open(p, encoding='utf-8') as f:
            d = json.load(f)
    except (OSError, ValueError):
        return None
    try:
        os.remove(p)
    except OSError:
        pass
    target = d.get('target') or ''
    if target and parse(current_version()) >= parse(target):
        return ('ok', current_version())
    tail = ''
    try:
        with open(d.get('log') or '', encoding='utf-8', errors='replace') as f:
            lines = [ln.rstrip() for ln in f if ln.strip()]
        tail = '\n'.join(lines[-12:])
    except OSError:
        tail = 'журнал установки не найден — установщик, похоже, не запустился (антивирус?)'
    return ('fail', target, tail)
