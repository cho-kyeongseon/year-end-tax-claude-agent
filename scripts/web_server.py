"""연말정산 실행 페이지 서버. 연말정산_실행.bat 을 더블클릭하면 켜진다.

- 브라우저 페이지(scripts/webapp/index.html)의 버튼으로 Claude Code의 /연말정산 명령을 실행한다.
  계산·검토 규칙은 여기에 없다. 모두 .claude/commands/연말정산.md 와 팀 지시파일을 그대로 쓴다.
- '작업현황' 탭은 연말정산_작업현황.html(make_dashboard.py가 만든 파일)을 그대로 보여 준다.
- 이 PC에서만 열린다(127.0.0.1). 외부 라이브러리는 필요 없다(대시보드 갱신만 openpyxl 사용).
- 대화 기록은 실행기록/ 에 남는다. 직원 정보가 들어가므로 GitHub에 올리지 않는다(.gitignore).

시험용 환경 변수: YEONMAL_CLAUDE(claude 실행 파일 경로), YEONMAL_RUNS(기록 폴더)
"""
import argparse
import glob
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
import uuid
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PAGE = os.path.join(ROOT, 'scripts', 'webapp', 'index.html')
DASH = os.path.join(ROOT, '연말정산_작업현황.html')
BASE = os.path.join(ROOT, '업체')
RUNS = os.environ.get('YEONMAL_RUNS') or os.path.join(ROOT, '실행기록')
TOKEN = secrets.token_urlsafe(24)
APP = 'yeonmal-web'
NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
NEW_CONSOLE = getattr(subprocess, 'CREATE_NEW_CONSOLE', 0)

# 페이지에서 실행할 때 물어보지 않고 허용하는 것. 여기에 없는 것(메일 발송, git push 등)은 자동으로 거절된다.
# 파일 쓰기는 acceptEdits 라서 작업 폴더 안에서만 된다.
ALLOWED = ['Read', 'Glob', 'Grep', 'Agent', 'Task', 'WebSearch', 'WebFetch', 'mcp__claude_ai_mcp_law',
           'Bash(python *)', 'Bash(py *)', 'Bash(ls *)', 'Bash(mkdir *)', 'Bash(cp *)', 'Bash(mv *)',
           'PowerShell(python *)', 'PowerShell(py *)', 'PowerShell(Get-ChildItem *)', 'PowerShell(Copy-Item *)',
           'PowerShell(Move-Item *)', 'PowerShell(New-Item *)']
GUIDE = ('지금은 웹 실행 페이지에서 실행 중이다. 사용자에게 물어볼 것이 있으면 답변 본문에 질문을 적고 거기서 차례를 끝낸다. '
         '사용자의 답은 다음 메시지로 온다. 확인이 필요한 일(기존 결과 처리, 자료 폴더 묶기, 컨펌)을 스스로 승인하지 않는다. '
         '메일은 보내지 않는다. 팀원 에이전트는 백그라운드로 돌리지 말고 끝날 때까지 기다린다.')
AGENTS = {'yeonmal-a-classifier': 'A 자료 담당', 'yeonmal-b-calculator': 'B 계산 담당',
          'yeonmal-c-tax-reviewer': 'C 세법 검토', 'yeonmal-d-final-reviewer': 'D 최종 검토'}

lock = threading.RLock()
runs = {}        # id -> 기록
proc = {'p': None, 'id': None}
auth = {'at': 0, 'ok': None, 'busy': False}


def now():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


# ---------- Claude Code 찾기 ----------
def find_claude():
    given = os.environ.get('YEONMAL_CLAUDE')
    if given:
        return given
    hit = shutil.which('claude.exe') or shutil.which('claude')
    if hit and hit.lower().endswith('.exe'):
        return hit
    home = os.path.join(os.path.expanduser('~'), '.local', 'bin', 'claude.exe')
    if os.path.exists(home):
        return home
    # 클로드 데스크톱 앱이 받아 둔 Claude Code (버전 폴더 중 가장 최근 것)
    local, roam = os.environ.get('LOCALAPPDATA', ''), os.environ.get('APPDATA', '')
    found = []
    for pat in (os.path.join(local, 'Claude-Data', '*', 'claude-code', '*', '*', 'claude.exe'),
                os.path.join(local, 'Packages', 'AnthropicPBC.Claude*', 'LocalCache', '*', 'Claude*', '**', 'claude-code', '**', 'claude.exe'),
                os.path.join(roam, 'Claude', 'claude-code', '**', 'claude.exe')):
        found += glob.glob(pat, recursive=True)
    return max(found, key=os.path.getmtime) if found else None


def clean_env():
    """다른 Claude 세션 안에서 서버를 켰어도 그 세션의 설정이 섞이지 않게 한다."""
    env = {k: v for k, v in os.environ.items() if not re.match(r'(CLAUDE|ANTHROPIC)', k)}
    env['CLAUDE_CODE_DISABLE_BACKGROUND_TASKS'] = '1'
    env['PYTHONUTF8'] = '1'
    return env


def check_auth():
    exe, ok = find_claude(), None
    try:
        if exe:
            r = subprocess.run([exe, 'auth', 'status'], capture_output=True, env=clean_env(), timeout=40,
                               stdin=subprocess.DEVNULL, creationflags=NO_WINDOW)
            ok = bool(json.loads(r.stdout.decode('utf-8', 'replace')).get('loggedIn'))
    except (OSError, ValueError, subprocess.SubprocessError):
        ok = None
    with lock:
        auth.update(at=time.time(), ok=ok, busy=False)


def claude_state():
    with lock:
        age = time.time() - auth['at']
        if not auth['busy'] and age > (600 if auth['ok'] else 8):
            auth['busy'] = True
            threading.Thread(target=check_auth, daemon=True).start()
        return {'found': bool(find_claude()), 'loggedIn': auth['ok'], 'checked': auth['at'] > 0}


# ---------- 업체·연도·작업현황 ----------
def valid(company, year):
    company, year = str(company or '').strip(), str(year or '').strip()
    if not company or len(company) > 60 or re.search(r'[\\/:*?"<>|\x00-\x1f]', company) or company[0] in '.-' or company[-1] == '.':
        raise ValueError('업체명을 확인해 주세요. \\ / : * ? " < > | 는 쓸 수 없어요.')
    if not re.fullmatch(r'20\d{2}', year):
        raise ValueError('귀속연도는 2026처럼 네 자리로 적어 주세요.')
    return company, year


def companies():
    out = {}
    if os.path.isdir(BASE):
        for c in sorted(os.listdir(BASE)):
            d = os.path.join(BASE, c)
            if os.path.isdir(d) and not c.startswith('.'):
                out[c] = sorted((y[:4] for y in os.listdir(d) if re.fullmatch(r'\d{4}귀속', y)), reverse=True)
    return out


def dash_state():
    """작업현황 파일에 들어 있는 데이터에서 업체·연도별 단계만 꺼낸다."""
    try:
        text = open(DASH, encoding='utf-8').read()
        d = json.loads(re.search(r'<script id="data" type="application/json">(.*?)</script>', text, re.S).group(1))
        return {'version': os.path.getmtime(DASH), 'made': d.get('made'),
                'sets': [{k: s.get(k) for k in ('업체', '연도', '날짜', 'steps')} for s in d.get('sets', [])]}
    except (OSError, AttributeError, ValueError):
        return {'version': 0, 'made': None, 'sets': []}


def refresh_dashboard():
    r = subprocess.run([sys.executable, os.path.join(ROOT, 'scripts', 'make_dashboard.py'), '--all', '--replace'],
                       cwd=ROOT, capture_output=True, env=clean_env(), timeout=120, creationflags=NO_WINDOW)
    if r.returncode:
        tail = (r.stderr or r.stdout).decode('utf-8', 'replace').strip().splitlines()
        raise ValueError('작업현황을 다시 만들지 못했어요: ' + (tail[-1] if tail else '원인 모름'))


# ---------- 실행 기록 ----------
def save(run):
    os.makedirs(RUNS, exist_ok=True)
    path = os.path.join(RUNS, run['id'] + '.json')
    with lock:
        body = json.dumps(run, ensure_ascii=False, indent=1)
        with open(path + '.tmp', 'w', encoding='utf-8') as f:
            f.write(body)
        os.replace(path + '.tmp', path)


def load_runs():
    for p in glob.glob(os.path.join(RUNS, '*.json')):
        try:
            r = json.load(open(p, encoding='utf-8'))
            if r['status'] == 'running':  # 서버가 꺼지면서 끊긴 실행
                r['status'] = 'stopped'
                r['events'].append({'kind': 'error', 'at': now(), 'text': '페이지 서버가 꺼져서 실행이 끊겼어요. 답변 칸에 "이어서 해줘"라고 보내면 이어갈 수 있어요.'})
            runs[r['id']] = r
        except (OSError, ValueError, KeyError):
            continue


def add(run, kind, text, **more):
    with lock:
        run['events'].append({'kind': kind, 'at': now(), 'text': text, **more})


def tool_line(name, i):
    base = lambda p: os.path.basename(str(p or '').replace('\\', '/'))
    if name in ('Agent', 'Task'):
        who = AGENTS.get(i.get('subagent_type'), i.get('subagent_type') or '팀원')
        return f'{who} 시작 · {i.get("description", "")}'
    if name in ('Read', 'Edit', 'Write'):
        return {'Read': '읽기', 'Edit': '고치기', 'Write': '쓰기'}[name] + ' · ' + base(i.get('file_path'))
    if name in ('Bash', 'PowerShell'):
        return '실행 · ' + str(i.get('description') or i.get('command', ''))[:120]
    if name in ('Glob', 'Grep'):
        return '찾기 · ' + str(i.get('pattern', ''))[:80]
    return '도구 · ' + name


def handle(run, m, team):
    t = m.get('type')
    if m.get('session_id') and not m.get('parent_tool_use_id'):
        run['session'] = m['session_id']
    content = (m.get('message') or {}).get('content')
    if t == 'assistant' and isinstance(content, list):
        sub = m.get('parent_tool_use_id')
        for b in content:
            if b.get('type') == 'text' and b.get('text', '').strip() and not sub:
                add(run, 'claude', b['text'])
            elif b.get('type') == 'tool_use':
                inp = b.get('input') or {}
                if b['name'] in ('Agent', 'Task'):
                    team[b['id']] = AGENTS.get(inp.get('subagent_type'), '팀원')
                    add(run, 'team', tool_line(b['name'], inp))
                else:
                    add(run, 'tool', tool_line(b['name'], inp), who=team.get(sub, '진행자'))
    elif t == 'user' and isinstance(content, list):
        for b in content:
            if b.get('type') == 'tool_result' and b.get('tool_use_id') in team:
                add(run, 'team', team[b['tool_use_id']] + (' 실패' if b.get('is_error') else ' 끝'))
    elif t == 'result':
        denied = sorted({d.get('tool_name', '') for d in m.get('permission_denials') or []})
        if denied:
            add(run, 'note', '허용 목록에 없어 거절된 동작이 있어요: ' + ', '.join(denied))
        if m.get('is_error'):
            add(run, 'error', str(m.get('result') or m.get('subtype') or '실행 중 오류가 났어요.'))
        return 'error' if m.get('is_error') else 'waiting'
    return None


def work(run, p, prompt):
    team, end, err = {}, None, []
    drain = threading.Thread(target=lambda: err.extend(p.stderr.read().decode('utf-8', 'replace').splitlines()), daemon=True)
    drain.start()
    try:
        p.stdin.write(prompt.encode('utf-8'))
        p.stdin.close()
        last = 0
        for raw in p.stdout:
            try:
                m = json.loads(raw.decode('utf-8', 'replace'))
            except ValueError:
                continue
            with lock:
                end = handle(run, m, team) or end
            if time.time() - last > 3:
                save(run)
                last = time.time()
    except OSError as e:
        err.append(str(e))
    p.wait()
    drain.join(5)
    with lock:
        if run['status'] == 'stopping':
            run['status'] = 'stopped'
            add(run, 'note', '사용자가 멈췄어요. 답변 칸에 적어 보내면 이어서 할 수 있어요.')
        elif end:
            run['status'] = end
        else:
            run['status'] = 'error'
            add(run, 'error', '실행이 끝까지 가지 못했어요. ' + ' '.join(err[-3:]))
        run['ended'] = now()
        proc.update(p=None, id=None)
        auth['at'] = 0
    save(run)
    try:
        refresh_dashboard()
    except (ValueError, OSError, subprocess.SubprocessError) as e:
        add(run, 'note', str(e))
        save(run)


def launch(run, prompt, shown):
    exe = find_claude()
    if not exe:
        raise ValueError('이 PC에서 Claude Code를 찾지 못했어요.')
    with lock:
        if proc['p']:
            raise ValueError('이미 실행 중인 작업이 있어요. 끝나거나 멈춘 뒤에 다시 해 주세요.')
        cmd = [exe, '-p', '--output-format', 'stream-json', '--verbose', '--permission-mode', 'acceptEdits',
               '--append-system-prompt', GUIDE, '--disallowedTools', 'AskUserQuestion', '--allowedTools', ','.join(ALLOWED)]
        if run.get('session'):
            cmd += ['--resume', run['session']]
        p = subprocess.Popen(cmd, cwd=ROOT, env=clean_env(), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                             stderr=subprocess.PIPE, creationflags=NO_WINDOW)
        proc.update(p=p, id=run['id'])
        runs[run['id']] = run
        run['status'] = 'running'
        add(run, 'me', shown)
    save(run)
    threading.Thread(target=work, args=(run, p, prompt), daemon=True).start()


def kill_tree(p):
    if os.name == 'nt':  # 내가 띄운 프로세스와 그 자식만 끝낸다
        subprocess.run(['taskkill', '/T', '/F', '/PID', str(p.pid)], capture_output=True, creationflags=NO_WINDOW)
    else:
        p.terminate()


# ---------- 페이지에서 부르는 동작 ----------
def do_start(b):
    company, year = valid(b.get('company'), b.get('year'))
    run = {'id': datetime.now().strftime('%Y%m%d-%H%M%S-') + uuid.uuid4().hex[:4], 'company': company, 'year': year,
           'started': now(), 'ended': None, 'session': None, 'status': 'new', 'events': []}
    prompt = f'/연말정산 {company} {year}'
    launch(run, prompt, prompt)
    return {'id': run['id']}


def do_reply(b):
    run, text = runs.get(b.get('id')), str(b.get('text') or '').strip()
    if not run or not text:
        raise ValueError('보낼 내용을 적어 주세요.')
    if not run.get('session'):
        raise ValueError('이어갈 대화가 없어요. 위에서 다시 실행해 주세요.')
    launch(run, text, text)
    return {'id': run['id']}


def do_stop(b):
    with lock:
        p = proc['p']
        if not p or proc['id'] != b.get('id'):
            raise ValueError('실행 중인 작업이 없어요.')
        runs[proc['id']]['status'] = 'stopping'
    kill_tree(p)
    return {}


def do_open(b):
    company, year = valid(b.get('company'), b.get('year'))
    d = os.path.join(BASE, company, year + '귀속')
    os.makedirs(d, exist_ok=True)
    os.startfile(d)
    return {}


def do_login(_):
    exe = find_claude()
    if not exe:
        raise ValueError('이 PC에서 Claude Code를 찾지 못했어요.')
    subprocess.Popen([exe, 'auth', 'login'], env=clean_env(), creationflags=NEW_CONSOLE)
    return {}


def do_refresh(_):
    refresh_dashboard()
    return {}


POSTS = {'start': do_start, 'reply': do_reply, 'stop': do_stop, 'open': do_open, 'login': do_login, 'refresh': do_refresh}


def get_state():
    with lock:
        rs = [{k: r.get(k) for k in ('id', 'company', 'year', 'started', 'status', 'session')} for r in runs.values()]
    std = glob.glob(os.path.join(ROOT, '.claude', 'yeonmal', '기준_*귀속.md'))
    return {'claude': claude_state(), 'companies': companies(), 'dash': dash_state(), 'active': proc['id'],
            'standards': sorted(re.findall(r'기준_(\d{4})귀속', ' '.join(std))),
            'runs': sorted(rs, key=lambda r: r['id'], reverse=True)[:30]}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, body, ctype='application/json; charset=utf-8'):
        if not isinstance(body, (bytes, str)):
            body = json.dumps(body, ensure_ascii=False)
        body = body.encode('utf-8') if isinstance(body, str) else body
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Frame-Options', 'SAMEORIGIN')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.end_headers()
        self.wfile.write(body)

    def local(self):
        """다른 사이트가 이 서버를 몰래 부르지 못하게 주소를 확인한다."""
        port = self.server.server_address[1]
        if self.headers.get('Host') in (f'127.0.0.1:{port}', f'localhost:{port}'):
            return True
        self.send(403, {'error': '허용되지 않은 주소예요.'})
        return False

    def do_GET(self):
        if not self.local():
            return
        u = urlparse(self.path)
        html = 'text/html; charset=utf-8'
        if u.path == '/':
            return self.send(200, open(PAGE, encoding='utf-8').read().replace('__TOKEN__', TOKEN), html)
        if u.path == '/dashboard':
            if not os.path.exists(DASH):
                return self.send(200, '<meta charset="utf-8"><p style="font-family:sans-serif;padding:24px">아직 작업현황이 없어요. 연말정산을 실행하면 만들어져요.</p>', html)
            return self.send(200, open(DASH, 'rb').read(), html)
        if u.path == '/api/ping':
            return self.send(200, {'app': APP, 'root': ROOT})
        if u.path == '/api/state':
            return self.send(200, get_state())
        if u.path == '/api/run':
            q = parse_qs(u.query)
            run = runs.get(q.get('id', [''])[0])
            if not run:
                return self.send(404, {'error': '기록이 없어요.'})
            since = q.get('since', ['0'])[0]
            since = int(since) if since.isdigit() else 0
            with lock:
                return self.send(200, {'id': run['id'], 'status': run['status'], 'session': bool(run.get('session')),
                                       'events': run['events'][since:], 'total': len(run['events'])})
        self.send(404, {'error': '없는 주소예요.'})

    def do_POST(self):
        if not self.local():
            return
        if not secrets.compare_digest(self.headers.get('X-Token', ''), TOKEN):
            return self.send(403, {'error': '페이지를 새로고침한 뒤 다시 해 주세요.'})
        fn = POSTS.get(self.path.replace('/api/', '', 1))
        if not fn:
            return self.send(404, {'error': '없는 동작이에요.'})
        try:
            size = int(self.headers.get('Content-Length') or 0)
            if size > 200_000:
                raise ValueError('내용이 너무 길어요.')
            self.send(200, fn(json.loads(self.rfile.read(size) or b'{}')))
        except (ValueError, OSError, subprocess.SubprocessError) as e:
            self.send(400, {'error': str(e)})


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False  # 윈도우에서 같은 포트로 두 번 켜지는 것을 막는다


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--port', type=int, default=8765)
    ap.add_argument('--no-browser', action='store_true')
    a = ap.parse_args()
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    srv = None
    for port in range(a.port, a.port + 10):
        url = f'http://127.0.0.1:{port}/'
        try:
            srv = Server(('127.0.0.1', port), Handler)
            break
        except OSError:
            try:  # 이미 켜져 있으면 그 페이지를 연다
                got = json.load(urllib.request.urlopen(url + 'api/ping', timeout=2))
                if got.get('app') == APP and got.get('root') == ROOT:
                    print('이미 켜져 있어요:', url)
                    if not a.no_browser:
                        webbrowser.open(url)
                    return
            except (OSError, ValueError):
                pass
    if not srv:
        raise SystemExit('쓸 수 있는 포트가 없어요.')
    load_runs()
    claude_state()
    print('연말정산 실행 페이지:', url)
    print('이 창을 닫으면 페이지와 실행 중인 작업이 멈춰요.')
    if not a.no_browser:
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        if proc['p']:
            kill_tree(proc['p'])


if __name__ == '__main__':
    main()
