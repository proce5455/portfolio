# -*- coding: utf-8 -*-
"""Financial data Excel builder — 파이썬 API 서버 (FastAPI).

브라우저 화면(Vite)이 /api/... 로 요청하면 dart_excel.build_excel을 실행하고, 만든 엑셀을 내려준다.
보통은 이 폴더에서 `npm run dev` 한 번으로 화면과 함께 실행된다 (직접 실행: python server.py).

폴더 설정 — 화면의 '설정'에서 지정 (이 폴더의 settings.json에 저장되어 다음 실행 때도 유지):
    API 키 폴더 : API.env.local(DART_API_KEY, KRX_ID, KRX_PW)이 있는 폴더 — 키는 서버만 읽고 브라우저로 보내지 않음
    모듈 폴더   : dart_excel_pipeline.py가 들어 있는 폴더 (예: ...\\DART 데이터 불러오기\\model_package).
                  dart_utils.py는 같은 폴더나 그 상위 폴더에 있으면 됨. 패키지 폴더째(model_package\\dart_excel\\)도 가능.
    엑셀 저장 폴더: 비우면 모듈 폴더의 상위 폴더\\output (캐시 .dart_cache도 그 아래)
  settings.json이 없으면 '이 폴더의 상위 폴더'를 기준으로 씀.
"""
import contextlib
import importlib
import io
import json
import logging
import os
import subprocess
import sys
import threading
import time
import uuid

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel

HERE = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = os.path.join(HERE, 'settings.json')
PORT = int(os.getenv('API_PORT', '8000'))
KEY_NAMES = ('DART_API_KEY', 'KRX_ID', 'KRX_PW')


# ── 설정 (폴더 경로) ────────────────────────────────────────────────────
DEFAULT_DIR = os.path.dirname(HERE)          # 설정을 저장하기 전에 쓰는 기본 폴더 (이 폴더의 상위 폴더)


def _load_settings():
    """저장된 설정(settings.json). 저장 전에는 빈 값 — 화면의 입력칸도 빈칸으로 보임."""
    s = {'env_dir': '', 'module_dir': '', 'out_dir': ''}
    if os.path.exists(SETTINGS_FILE):
        with open(SETTINGS_FILE, encoding='utf-8') as fp:
            saved = json.load(fp)
        if saved.get('data_dir') and not saved.get('module_dir'):     # 예전 설정(데이터 폴더) → 모듈 폴더로
            saved['module_dir'] = os.path.join(saved['data_dir'], 'model_package')
        s.update({k: v for k, v in saved.items() if k in s and v is not None})
    return s


SETTINGS = _load_settings()


def paths():
    """실제로 쓰는 경로 — 빈 설정은 기본값(이 폴더의 상위 폴더 기준)으로."""
    env_dir = SETTINGS['env_dir'] or DEFAULT_DIR
    module_dir = SETTINGS['module_dir'] or os.path.join(DEFAULT_DIR, 'model_package')
    return {'env_file': os.path.join(env_dir, 'API.env.local'),
            'module_dir': module_dir,
            'out_dir': SETTINGS['out_dir'] or os.path.join(os.path.dirname(module_dir), 'output'),
            'saved': os.path.exists(SETTINGS_FILE)}


def _apply_env():
    """API 키 폴더의 API.env.local을 읽어 환경변수로 (폴더를 바꾸면 이전 키는 지우고 다시 읽음)."""
    for k in KEY_NAMES:
        os.environ.pop(k, None)
    f = paths()['env_file']
    if os.path.exists(f):
        try:
            from dotenv import dotenv_values
            for k, v in dotenv_values(f).items():
                if k and v is not None:
                    os.environ[k] = v
        except ImportError:                       # python-dotenv가 없으면 단순 파싱
            with open(f, encoding='utf-8-sig') as fp:
                for line in fp:
                    if '=' in line and not line.lstrip().startswith('#'):
                        k, v = line.split('=', 1)
                        os.environ[k.strip()] = v.strip().strip('"').strip("'")


_PIPE = {'mod': None, 'dir': None}


def _module_kind(d):
    """모듈 폴더 구성: 'file' = dart_excel_pipeline.py가 바로 있음 / 'package' = dart_excel 패키지 폴더가 있음 / None."""
    if os.path.isfile(os.path.join(d, 'dart_excel_pipeline.py')):
        return 'file'
    if os.path.isfile(os.path.join(d, 'dart_excel', 'dart_excel_pipeline.py')):
        return 'package'
    return None


def _pipeline():
    """파이프라인 모듈(모듈 폴더)을 처음 필요할 때 불러옴."""
    d = paths()['module_dir']
    if _PIPE['mod'] is not None:
        if os.path.normcase(_PIPE['dir']) != os.path.normcase(d):
            raise RuntimeError('모듈 폴더를 바꿨습니다 — 터미널에서 Ctrl+C 후 다시 실행하세요.')
        return _PIPE['mod']
    kind = _module_kind(d)
    if kind is None:
        raise RuntimeError(f'모듈 폴더에 dart_excel_pipeline.py가 없습니다: {d} — 폴더 설정을 확인하세요.')
    for p in (os.path.dirname(d), d):              # dart_utils.py가 모듈 폴더 안이나 그 상위 폴더에 있어도 찾도록
        if p not in sys.path:
            sys.path.insert(0, p)
    mod = importlib.import_module('dart_excel_pipeline' if kind == 'file' else 'dart_excel')
    _PIPE.update(mod=mod, dir=d)
    return mod


def _check():
    p = paths()
    d = p['module_dir']
    kind = _module_kind(d)
    utils_ok = any(os.path.isfile(os.path.join(x, 'dart_utils.py'))
                   for x in (d, os.path.join(d, 'dart_excel'), os.path.dirname(d)))
    return {'env_file': os.path.exists(p['env_file']), 'dart': bool(os.getenv('DART_API_KEY')),
            'krx': bool(os.getenv('KRX_ID') and os.getenv('KRX_PW')),
            'package': bool(kind) and utils_ok, 'pipeline_file': bool(kind), 'utils_file': utils_ok,
            'restart': _PIPE['dir'] is not None and os.path.normcase(_PIPE['dir']) != os.path.normcase(d)}


_apply_env()
app = FastAPI(title='Financial data Excel builder API')

# ── 작업 관리 (DART 요청 제한 때문에 한 번에 하나만 실행) ─────────────────
JOBS = {}
LOCK = threading.Lock()


class BuildRequest(BaseModel):
    company: str
    start: str = ''
    end: str = ''
    unit: str = '천원'
    detail: str = 'core'
    use_price: bool = True


class SettingsRequest(BaseModel):
    env_dir: str
    module_dir: str
    out_dir: str = ''


class _JobLog(io.TextIOBase):
    """파이프라인의 진행 메시지(print·경고)를 작업 로그에 모으고, 서버 콘솔에도 그대로 출력."""

    def __init__(self, job, echo):
        self.job, self.echo = job, echo

    def write(self, s):
        self.echo.write(s)
        for line in s.replace('\r', '\n').splitlines():
            if line.strip():
                self.job['log'].append(line.rstrip())
        return len(s)

    def flush(self):
        self.echo.flush()


def _run(job, req):
    log = _JobLog(job, sys.__stdout__)
    handler = logging.StreamHandler(log)
    handler.setLevel(logging.WARNING)
    logging.getLogger().addHandler(handler)
    blocked_cls = ()
    try:
        mod = _pipeline()
        blocked_cls = mod.DartBlockedError
        p = paths()
        os.makedirs(p['out_dir'], exist_ok=True)
        with contextlib.redirect_stdout(log):
            path = mod.build_excel(req.company.strip(), req.start.strip() or None, req.end.strip() or None,
                                   p['out_dir'], env_file=p['env_file'] if os.path.exists(p['env_file']) else None,
                                   unit=req.unit, use_price=req.use_price, detail=req.detail)
        job.update(state='done', file=os.path.basename(path), message='완료')
    except Exception as e:
        if blocked_cls and isinstance(e, blocked_cls):
            job.update(state='blocked', message=str(e))
        else:
            job.update(state='error', message=f'{type(e).__name__}: {e}')
    finally:
        logging.getLogger().removeHandler(handler)
        job['finished'] = time.time()
        LOCK.release()


# ── API ────────────────────────────────────────────────────────────────
@app.get('/api/status')
def status():
    running = next((j for j in JOBS.values() if j['state'] == 'running'), None)
    return {'settings': SETTINGS, 'paths': paths(), 'check': _check(), 'running': running and running['id']}


@app.post('/api/settings')
def save_settings(req: SettingsRequest):
    env_dir, module_dir = req.env_dir.strip().strip('"'), req.module_dir.strip().strip('"')
    for nm, d in (('API 키 폴더', env_dir), ('모듈 폴더', module_dir)):
        if not d:
            raise HTTPException(400, f'{nm}를 입력하세요.')
        if not os.path.isdir(d):
            raise HTTPException(400, f'{nm}가 없습니다: {d}')
    if LOCK.locked():
        raise HTTPException(409, '작업이 진행 중일 때는 설정을 바꿀 수 없습니다.')
    SETTINGS.update(env_dir=os.path.abspath(env_dir), module_dir=os.path.abspath(module_dir),
                    out_dir=os.path.abspath(req.out_dir.strip().strip('"')) if req.out_dir.strip() else '')
    with open(SETTINGS_FILE, 'w', encoding='utf-8') as fp:
        json.dump(SETTINGS, fp, ensure_ascii=False, indent=2)
    _apply_env()
    return status()


_PICK_SCRIPT = r'''
import tkinter as tk
from tkinter import filedialog
root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
p = filedialog.askdirectory(title={title!r}, initialdir={init!r}, mustexist=True)
print(p or '')
'''


@app.post('/api/pick-folder')
def pick_folder(title: str = '폴더 선택', initial: str = ''):
    """이 PC에 폴더 선택 창을 띄워 고른 경로를 돌려줌 (브라우저는 보안상 실제 경로를 알 수 없어서 서버가 대신 띄움)."""
    init = initial if os.path.isdir(initial) else os.path.expanduser('~')
    try:
        r = subprocess.run([sys.executable, '-c', _PICK_SCRIPT.format(title=title, init=init)],
                           capture_output=True, text=True, encoding='utf-8', timeout=600)
    except Exception as e:
        raise HTTPException(500, f'폴더 선택 창을 열 수 없습니다 — 경로를 직접 붙여 넣으세요 ({e})')
    if r.returncode != 0:
        raise HTTPException(500, '폴더 선택 창을 열 수 없습니다 — 경로를 직접 붙여 넣으세요.')
    return {'path': os.path.normpath(r.stdout.strip()) if r.stdout.strip() else ''}


@app.post('/api/build')
def build(req: BuildRequest):
    if not req.company.strip():
        raise HTTPException(400, 'Company code를 입력하세요.')
    if not os.getenv('DART_API_KEY'):
        raise HTTPException(400, f"DART_API_KEY가 없습니다 — 설정의 API 키 폴더에 API.env.local이 있는지 확인하세요 "
                                 f"({paths()['env_file']})")
    if not LOCK.acquire(blocking=False):
        raise HTTPException(409, '다른 작업이 진행 중입니다. 끝난 뒤 다시 시도하세요.')
    job = {'id': uuid.uuid4().hex[:8], 'company': req.company.strip(), 'state': 'running', 'log': [],
           'file': None, 'message': '', 'started': time.time(), 'finished': None}
    JOBS[job['id']] = job
    threading.Thread(target=_run, args=(job, req), daemon=True).start()
    return {'job_id': job['id']}


@app.get('/api/jobs/{job_id}')
def job_status(job_id: str):
    job = JOBS.get(job_id)
    if job is None:
        raise HTTPException(404, '작업을 찾을 수 없습니다.')
    end = job['finished'] or time.time()
    return {**{k: job[k] for k in ('id', 'company', 'state', 'file', 'message')},
            'log': job['log'][-200:], 'elapsed': round(end - job['started'])}


@app.get('/api/files')
def files():
    d = paths()['out_dir']
    if not os.path.isdir(d):
        return []
    out = []
    for f in os.listdir(d):
        p = os.path.join(d, f)
        if f.endswith('.xlsx') and not f.startswith('~$') and os.path.isfile(p):
            out.append({'name': f, 'size': os.path.getsize(p), 'mtime': os.path.getmtime(p)})
    return sorted(out, key=lambda x: x['mtime'], reverse=True)


@app.get('/api/files/{name}')
def download(name: str):
    if name != os.path.basename(name) or not name.endswith('.xlsx'):
        raise HTTPException(400, '잘못된 파일 이름')
    p = os.path.join(paths()['out_dir'], name)
    if not os.path.isfile(p):
        raise HTTPException(404, '파일이 없습니다.')
    return FileResponse(p, filename=name,
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
    import uvicorn
    p = paths()
    print(f"[API] http://127.0.0.1:{PORT}  ·  키 파일 {p['env_file']}  ·  저장 폴더 {p['out_dir']}")
    uvicorn.run(app, host='127.0.0.1', port=PORT, log_level='warning')
