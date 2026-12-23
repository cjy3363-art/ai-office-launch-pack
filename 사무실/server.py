# -*- coding: utf-8 -*-
"""AI 사무실 서버 — 직원(서브에이전트)이 보이고, 그 화면에서 일을 시킨다.

    python 사무실/server.py        →  http://127.0.0.1:8817/   (사무실_열기.bat · .command 가 이것을 부른다)

뒤에서 도는 방식
- 파이썬 표준 라이브러리만 쓴다(설치할 것 없음).
- 화면에서 지시가 오면 회사 폴더(이 파일의 한 단계 위)에서 이 PC의 Claude Code를 헤드리스로 한 번 실행한다.
      claude -p --output-format stream-json --verbose --model sonnet --permission-mode acceptEdits --allowedTools …
  프롬프트는 표준 입력으로 넘긴다. Pro 구독 로그인 그대로 쓰고, API 키 환경 변수(ANTHROPIC_API_KEY 등)는 지우고 실행한다.
- 실행 기록(stream-json)을 줄마다 읽어 «누가 지금 일하는지 · 어떤 파일을 다루는지»를 화면에 SSE로 보낸다.
      system/task_started   → 팀장이 직원을 불렀다(subagent_type = 직원 이름, task_id 기억)
      assistant + agent_id  → 그 직원 안쪽의 도구 호출(subagent_type · parent_tool_use_id 가 함께 붙어 온다)
      system/task_updated   → 직원이 일을 끝냈다(patch.status = completed)
      system/task_notification → 직원이 팀장에게 돌려준 보고(summary)
      assistant (agent_id 없음) → 팀장 자신의 호출
      result                → 끝, 비용(total_cost_usd) · 시간
- 한 번에 한 지시만 돈다(대기열). 지시마다 새 대화로 시작한다(이어서는 «직전 대화에 이어서»를 고른 때만 --resume).
- 헤드리스는 이 폴더를 «신뢰한 폴더»로 보지 않아 CLAUDE.md와 .claude/settings.json 허용 목록을 읽지 않는다(2.1.353 실측).
  그래서 CLAUDE.md는 --append-system-prompt 로, 허용 목록은 --allowedTools 로 직접 넘긴다. 전체 허용(bypass)은 쓰지 않는다.
- 127.0.0.1 에서만 받고 Host · Origin 을 확인한다.

기록(사무실/기록/)
  지시.jsonl       지시 하나에 한 줄(무엇을 · 누가 · 시간 · 비용 · 팀장 보고)
  업무기록.jsonl   누가 언제 무엇을 했나(맡김 · 파일 · 끝남 · 검수 · 권한 거부)
  승인.jsonl       결재함에서 사람이 누른 승인 · 보류
  실행/<지시>.jsonl  Claude Code 실행 기록 원본(줄마다 «도착 시각<TAB>stream-json»)
  상태.json        책상 상태(서버를 다시 켜도 이어 보이게)
"""
import json
import os
import queue
import re
import shutil
import signal
import subprocess
import sys
import threading
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

OFFICE = Path(__file__).resolve().parent
ROOT = OFFICE.parent
REC = OFFICE / "기록"
RUNS = REC / "실행"
PORT = int(os.environ.get("OFFICE_PORT", "8817"))
MODEL = os.environ.get("OFFICE_MODEL", "sonnet")
TIMEOUT_SEC = float(os.environ.get("OFFICE_TIMEOUT_MIN", "20")) * 60

# 팀장과 직원이 쓰는 도구. Bash 는 아래 명령만(그 밖의 명령은 헤드리스에서 자동으로 거부된다).
BASE_TOOLS = ["Read", "Edit", "Write", "Glob", "Grep", "Agent", "Task"]
EXTRA_BASH = ["Bash(PYTHONIOENCODING=utf-8 python:*)"]  # 영상 담당이 한글 출력 때문에 붙이는 형태(9주 목 실측에서 거부됐던 명령)

STATUS = ("대기", "일하는 중", "검수 대기", "반려됨", "끝남")
VERB = {"Read": "읽는 중", "Write": "쓰는 중", "Edit": "고치는 중", "MultiEdit": "고치는 중", "NotebookEdit": "고치는 중",
        "Bash": "실행 중", "PowerShell": "실행 중", "Glob": "찾는 중", "Grep": "찾는 중", "Agent": "맡기는 중", "Task": "맡기는 중",
        "SendMessage": "이어서 지시", "TodoWrite": "할 일 정리"}
FILE_RE = re.compile(r"[\w가-힣./\\-]+\.(?:py|csv|xlsx|md|json|html|mp4|png|txt)")


def now():
    return time.time()


def hhmm(t):
    return datetime.fromtimestamp(t).strftime("%H:%M:%S")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def load_json(p, default):
    try:
        return json.loads(Path(p).read_text(encoding="utf-8"))
    except Exception:
        return default


def append_jsonl(p, obj):
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "a", encoding="utf-8") as f:
        f.write(json.dumps(obj, ensure_ascii=False) + "\n")


def read_jsonl(p, limit=None):
    if not p.exists():
        return []
    rows = []
    for ln in p.read_text(encoding="utf-8").splitlines():
        try:
            rows.append(json.loads(ln))
        except ValueError:
            pass
    return rows[-limit:] if limit else rows


# ───────────────────────── 회사 정보: 직원 명부 · 표시 · 단추 ─────────────────────────
def parse_agent(p: Path) -> dict:
    t = p.read_text(encoding="utf-8")
    parts = t.split("---", 2)
    fm = dict(re.findall(r"^([\w-]+):\s*(.+)$", parts[1], re.M)) if len(parts) >= 3 else {}
    body = parts[2] if len(parts) >= 3 else t

    def section(name):
        m = re.search(rf"^## {name}[^\n]*\n(.*?)(?=^## |\Z)", body, re.S | re.M)
        return m.group(1).strip() if m else ""

    def files(s):
        return list(dict.fromkeys(re.findall(r"`([^`\s]+\.(?:csv|xlsx|md|json|html|mp4|py|png))`", s)))

    tone = section("말투").split("\n")[0]
    return {"id": fm.get("name", p.stem), "desc": fm.get("description", ""), "model": fm.get("model", ""),
            "tools": [x.strip() for x in fm.get("tools", "").split(",") if x.strip()],
            "ins": files(section("받는 것")), "outs": files(section("내는 것")), "tone": tone}


HEX = re.compile(r"^#[0-9a-fA-F]{6}$")
HAIRS = ["short", "bob", "bun", "long", "cap", "crop", "side"]
MOODS = ["밤", "낮", "나무"]
PROPS = ["화분", "커피머신", "소파", "화이트보드", "책장", "고양이", "러그"]


def num(v, lo, hi, default):
    try:
        return max(lo, min(hi, round(float(v))))
    except (TypeError, ValueError):
        return default


def my_props():
    """사무실/소품/*.svg — Claude에게 그려 달라고 한 소품. 화면은 그림으로만 불러온다(안의 스크립트는 돌지 않는다)."""
    d = OFFICE / "소품"
    return [p.stem for p in sorted(d.glob("*.svg"))][:40] if d.exists() else []


def clean_decor(d):
    """꾸미기.json — 화면의 «꾸미기»나 Claude가 고친다. 모르는 값은 버리고 기본값을 쓴다."""
    d = d if isinstance(d, dict) else {}
    kinds = PROPS + my_props()
    props = []
    for p in (d.get("소품") or [])[:40]:
        if isinstance(p, dict) and p.get("종류") in kinds:
            props.append({"종류": p["종류"], "x": num(p.get("x"), 30, 970, 500), "y": num(p.get("y"), 30, 610, 420),
                          "크기": num(p.get("크기"), 40, 300, 100), "글": str(p.get("글") or "")[:40]})
    seats = {}
    for k, v in (d.get("배치") or {}).items():
        if isinstance(v, (list, tuple)) and len(v) == 2:
            seats[str(k)[:60]] = [num(v[0], 90, 910, 366), num(v[1], 70, 540, 264)]
    return {"회사": str(d.get("회사") or "")[:30], "한줄소개": str(d.get("한줄소개") or "")[:60],
            "분위기": d.get("분위기") if d.get("분위기") in MOODS else "밤",
            "포인트색": d.get("포인트색") if HEX.match(str(d.get("포인트색") or "")) else "#F2A65A",
            "검수실이름": str(d.get("검수실이름") or "검수실")[:12], "배치": seats, "소품": props}


def decor():
    return clean_decor(load_json(OFFICE / "꾸미기.json", {}))


def write_json(p, obj):
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, p)


PALETTE = ["#6F8A5E", "#3F6F8A", "#C8743A", "#8A5A44", "#6A5A8C", "#B0413E", "#5E7F86", "#9A7A3A"]
SEATS = ["a1", "a2", "a3", "b1", "b2", "b3"]


def company():
    disp = load_json(OFFICE / "직원표시.json", {})
    agents = {}
    for p in sorted((ROOT / ".claude" / "agents").glob("*.md")):
        try:
            a = parse_agent(p)
            agents[a["id"]] = a
        except Exception as e:
            log("직원 파일을 읽지 못함", p.name, e)
    order = [d["id"] for d in disp.get("직원", []) if d.get("id") in agents] + [k for k in agents if k not in
                                                                              {d.get("id") for d in disp.get("직원", [])}]
    reviewer = disp.get("검수직원") if disp.get("검수직원") in agents else next((k for k in order if "red" in k or "review" in k), None)
    staff = []
    free = [s for s in SEATS]
    for i, k in enumerate(order):
        d = next((x for x in disp.get("직원", []) if x.get("id") == k), {})
        seat = "review" if k == reviewer else (d.get("자리") if d.get("자리") in SEATS else None)
        if seat in free:
            free.remove(seat)
        staff.append({**agents[k], "이름": d.get("이름", k), "직함": d.get("직함", agents[k]["desc"][:24]),
                      "색": d["색"] if HEX.match(str(d.get("색") or "")) else PALETTE[i % len(PALETTE)],
                      "머리": d["머리"] if d.get("머리") in HAIRS else HAIRS[i % 6],
                      "안경": bool(d.get("안경")), "자리": seat, "검수받음": d.get("검수받음", k != reviewer), "예시": d.get("예시", "")})
    for s in staff:  # 자리를 정하지 않은 직원은 빈 책상에
        if not s["자리"]:
            s["자리"] = free.pop(0) if free else "b3"
    return {"회사": decor()["회사"] or disp.get("회사") or ROOT.name, "팀장": disp.get("팀장", {"이름": "팀장", "직함": "메인 대화"}),
            "검수기록": disp.get("검수기록", "출시패키지/검수기록.md"), "검수직원": reviewer, "직원": staff}


def buttons():
    return load_json(OFFICE / "업무단추.json", {}).get("단추", [])


def replays():
    d = OFFICE / "기록" / "지난실행"
    return [{"file": f"기록/지난실행/{f.name}", "name": f.stem} for f in sorted(d.glob("*.jsonl"))] if d.exists() else []


def claude_md():
    p = ROOT / "CLAUDE.md"
    return p.read_text(encoding="utf-8") if p.exists() else ""


def allowed_tools():
    st = load_json(ROOT / ".claude" / "settings.json", {})
    allow = (st.get("permissions") or {}).get("allow") or []
    out = []
    for x in BASE_TOOLS + list(allow) + EXTRA_BASH:
        if x not in out:
            out.append(x)
    return out


def find_claude():
    env = os.environ.get("CLAUDE_BIN")
    if env and Path(env).exists():
        return env
    p = shutil.which("claude")
    if p:
        return p
    home = Path(os.path.expanduser("~"))
    pats = ["anthropic.claude-code-*/resources/native-binary/claude.exe", "anthropic.claude-code-*/resources/native-binary/claude"]
    found = []
    for base in (home / ".vscode" / "extensions", home / ".cursor" / "extensions"):
        for pat in pats:
            found += list(base.glob(pat))

    def ver(x):
        m = re.search(r"claude-code-([\d.]+)", str(x))
        return [int(n) for n in m.group(1).split(".") if n] if m else [0]
    found.sort(key=ver)
    return str(found[-1]) if found else None


# ───────────────────────── 검수기록 → 결재함 ─────────────────────────
HEAD = re.compile(r"^##\s+(.+?)\s+(?:—|–|-)\s+(.+?)\s+(?:—|–|-)\s+(통과|반려|승인)\s*$", re.M)


def rel(path: str) -> str:
    """절대 경로를 회사 폴더 기준 상대 경로로."""
    if not path:
        return ""
    s = str(path).replace("\\", "/")
    r = str(ROOT).replace("\\", "/")
    if s.lower().startswith(r.lower()):
        s = s[len(r):].lstrip("/")
    return s


def target_key(target: str) -> str:
    m = FILE_RE.search(target)
    return (m.group(0) if m else target).replace("\\", "/")


def owner_of(path: str, staff: list) -> str | None:
    for s in staff:
        for o in s["outs"]:
            if path.endswith(o) or o.endswith(path):
                return s["id"]
    return None


def parse_reviews(co=None):
    co = co or company()
    p = ROOT / co["검수기록"]
    if not p.exists():
        return []
    t = p.read_text(encoding="utf-8")
    heads = list(HEAD.finditer(t))
    out = []
    for i, m in enumerate(heads):
        body = t[m.end(): heads[i + 1].start() if i + 1 < len(heads) else len(t)].strip()
        key = target_key(m.group(2))
        ow = re.search(r"담당:\s*([\w-]+)", body)
        owner = (ow.group(1) if ow else None) or owner_of(key, co["직원"])
        issues = max(0, len([ln for ln in body.splitlines() if ln.startswith("|")]) - 2)
        out.append({"no": i + 1, "label": m.group(1), "target": m.group(2), "key": key, "verdict": m.group(3),
                    "owner": owner, "issues": issues if m.group(3) == "반려" else 0, "body": body[:8000]})
    return out


def approvals():
    return read_jsonl(REC / "승인.jsonl")


# ───────────────────────── 산출물 서랍 ─────────────────────────
def drawers(co=None):
    co = co or company()
    written = {}
    for r in read_jsonl(REC / "업무기록.jsonl"):
        if r.get("kind") == "file" and r.get("act") in ("쓰는 중", "고치는 중") and r.get("who"):
            written.setdefault(r["who"], []).append(r.get("file", ""))
    out = {}
    for s in co["직원"]:
        paths = list(dict.fromkeys([o for o in s["outs"] if "/" in o] + written.get(s["id"], [])))
        files = []
        for pth in paths:
            f = ROOT / pth
            if f.is_file() and ".git" not in f.parts:
                st = f.stat()
                files.append({"path": pth, "name": f.name, "size": st.st_size, "mtime": st.st_mtime,
                              "kind": "작업" if pth.startswith("작업/") else ("인계" if pth.startswith("인계/") else "산출물")})
        files.sort(key=lambda x: ({"산출물": 0, "인계": 1, "작업": 2}[x["kind"]], -x["mtime"]))
        out[s["id"]] = files
    return out


# ───────────────────────── 실행 기록(stream-json) 읽기 ─────────────────────────
def short_cmd(c: str) -> str:
    c = re.sub(r'^\s*cd\s+("[^"]*"|\S+)\s*(&&|;)\s*', "", c or "")
    for r in (str(ROOT), str(ROOT).replace("\\", "/")):
        c = c.replace(r + "/", "").replace(r + "\\", "").replace(r, ".")
    return c.strip().splitlines()[0][:90] if c.strip() else ""


class StreamReader:
    """stream-json 한 줄 → 화면에 보낼 변화 목록. 서버와 떨어져 있어 지난 실행 기록에도 그대로 쓸 수 있다."""

    def __init__(self, staff_ids):
        self.staff_ids = set(staff_ids)
        self.tasks = {}        # task_id → 직원
        self.cmds = {}         # tool_use_id → (누가, 명령)
        self.session = None
        self.cost = None
        self.result = None
        self.api_key_source = None
        self.agents_loaded = []

    def who_of(self, o):
        if o.get("agent_id") or o.get("parent_tool_use_id"):
            return o.get("subagent_type") or self.tasks.get(o.get("agent_id")) or "직원"
        return "lead"

    def describe(self, name, inp):
        f = inp.get("file_path") or inp.get("notebook_path") or inp.get("path") or ""
        if "/.claude/projects/" in str(f).replace("\\", "/"):
            return "Claude 작업 메모", ""
        if name in ("Bash", "PowerShell"):
            c = inp.get("command", "")
            m = FILE_RE.findall(short_cmd(c))
            return rel(m[-1]) if m else "", short_cmd(c)
        if name in ("Glob", "Grep"):
            return rel(f), inp.get("pattern", "")
        return rel(f), ""

    def feed(self, o):
        ty, st = o.get("type"), o.get("subtype")
        out = []
        if ty == "system" and st == "init":
            self.session = o.get("session_id") or self.session
            self.api_key_source = o.get("apiKeySource")
            self.agents_loaded = o.get("agents") or []
            out.append(("session", {"session": self.session, "apiKeySource": self.api_key_source,
                                    "agents": [a for a in self.agents_loaded if a in self.staff_ids]}))
        elif ty == "system" and st == "task_started" and o.get("task_type", "local_agent") == "local_agent":
            who = o.get("subagent_type") or self.tasks.get(o.get("task_id")) or "직원"
            again = o.get("task_id") in self.tasks
            self.tasks[o.get("task_id")] = who
            out.append(("assign", {"staff": who, "desc": o.get("description") or "", "again": again,
                                   "prompt": (o.get("prompt") or "")[:400], "task": o.get("task_id")}))
        elif ty == "system" and st == "task_updated":
            p = o.get("patch") or {}
            if p.get("status") in ("completed", "failed", "killed") and o.get("task_id") in self.tasks:
                out.append(("done", {"staff": self.tasks[o["task_id"]], "status": p["status"], "task": o["task_id"]}))
        elif ty == "system" and st == "task_notification":
            if o.get("task_id") in self.tasks and o.get("summary"):
                out.append(("report", {"staff": self.tasks[o["task_id"]], "text": o["summary"][:600]}))
        elif ty == "system" and st == "permission_denied":
            who, cmd = self.cmds.get(o.get("tool_use_id"), ("lead", ""))
            out.append(("denied", {"who": who, "tool": o.get("tool_name"), "cmd": cmd,
                                   "reason": o.get("decision_reason") or o.get("message") or ""}))
        elif ty == "assistant":
            who = self.who_of(o)
            for c in (o.get("message") or {}).get("content") or []:
                if c.get("type") == "tool_use":
                    name, inp = c.get("name"), c.get("input") or {}
                    if who == "lead" and name in ("Agent", "Task"):
                        out.append(("lead", {"doing": f"맡기는 중 · {inp.get('subagent_type', '')}", "to": inp.get("subagent_type"),
                                             "desc": inp.get("description", "")}))
                        continue
                    if who == "lead" and name == "SendMessage":
                        to = self.tasks.get(inp.get("to"), inp.get("to"))
                        out.append(("lead", {"doing": f"이어서 지시 · {to}", "to": to, "desc": inp.get("summary", "")}))
                        continue
                    f, detail = self.describe(name, inp)
                    self.cmds[c.get("id")] = (who, detail or f)
                    out.append(("act", {"who": who, "tool": name, "verb": VERB.get(name, name), "file": f, "detail": detail}))
                elif c.get("type") == "text" and who == "lead" and c.get("text", "").strip():
                    out.append(("say", {"who": "lead", "text": c["text"].strip()[:400]}))
        elif ty == "result":
            self.cost = o.get("total_cost_usd", self.cost)
            self.result = o
            out.append(("result", {"cost": o.get("total_cost_usd"), "duration_ms": o.get("duration_ms"),
                                   "text": (o.get("result") or "")[:3000], "is_error": o.get("is_error"),
                                   "turns": o.get("num_turns")}))
        return out


# ───────────────────────── 사무실 상태 ─────────────────────────
LOCK = threading.RLock()
CLIENTS: list[queue.Queue] = []
ORDERS: queue.Queue = queue.Queue()
S = {"staff": {}, "lead": {"status": "대기", "doing": "", "since": None}, "running": None, "queue": [],
     "last_session": None, "session_cost": {}, "proc": None, "claude": None}


def broadcast(kind, data):
    msg = json.dumps({"kind": kind, **data}, ensure_ascii=False)
    for q in list(CLIENTS):
        try:
            q.put_nowait(msg)
        except queue.Full:
            pass


def initial_status(co):
    """기록이 없을 때: 검수기록의 마지막 판정으로 책상 상태를 정한다."""
    revs = parse_reviews(co)
    dr = drawers(co)
    st = {}
    for s in co["직원"]:
        mine = [r for r in revs if r["owner"] == s["id"]]
        if mine:
            last = {}
            for r in mine:
                last[r["key"]] = r["verdict"]
            stt = "반려됨" if "반려" in last.values() else "끝남"
        elif s["id"] == co["검수직원"] and revs:
            stt = "끝남"
        elif dr.get(s["id"]):
            stt = "끝남"
        else:
            stt = "대기"
        st[s["id"]] = {"status": stt, "doing": "", "since": None}
    return st


def load_state():
    co = company()
    saved = load_json(REC / "상태.json", {})
    base = initial_status(co)
    for k, v in (saved.get("staff") or {}).items():
        if k in base and v.get("status") in STATUS and v["status"] != "일하는 중":
            base[k] = {"status": v["status"], "doing": v.get("doing", "") if v["status"] != "일하는 중" else "", "since": None}
    S["staff"] = base
    S["last_session"] = saved.get("last_session")
    S["session_cost"] = saved.get("session_cost", {})


def save_state():
    REC.mkdir(parents=True, exist_ok=True)
    (REC / "상태.json").write_text(json.dumps({"staff": S["staff"], "last_session": S["last_session"],
                                             "session_cost": S["session_cost"]}, ensure_ascii=False, indent=2), encoding="utf-8")


def set_staff(sid, **kw):
    with LOCK:
        cur = S["staff"].setdefault(sid, {"status": "대기", "doing": "", "since": None})
        if kw.get("status") == "일하는 중" and cur.get("status") != "일하는 중":
            cur["since"] = now()
        if kw.get("status") and kw["status"] != "일하는 중":
            cur["since"] = None
        cur.update(kw)
        broadcast("staff", {"id": sid, **cur})


def set_lead(**kw):
    with LOCK:
        S["lead"].update(kw)
        broadcast("lead", S["lead"])


def clean(s):
    """기록에 남는 글에서 회사 폴더의 절대 경로와 사용자 폴더 이름을 지운다(개인 PC 경로가 화면 · 파일에 남지 않게)."""
    if not isinstance(s, str):
        return s
    r = str(ROOT)
    for v in (r + "\\", r + "/", r.replace("\\", "/") + "/", r.replace("\\", "\\\\") + "\\\\", r, r.replace("\\", "/")):
        s = s.replace(v, "")
    return re.sub(r"[A-Za-z]:(?:\\\\|\\|/)+Users(?:\\\\|\\|/)+[^\\/\s\"']+", "(사용자 폴더)", s)


def record(order_id, kind, who, text, **extra):
    row = {"t": now(), "order": order_id, "kind": kind, "who": who, "text": clean(text), **{k: clean(v) for k, v in extra.items()}}
    append_jsonl(REC / "업무기록.jsonl", row)
    broadcast("log", {"row": row})


def state_payload():
    co = company()
    with LOCK:
        fresh = [s["id"] for s in co["직원"] if s["id"] not in S["staff"]]
        if fresh:  # 사무실을 연 뒤에 들어온 직원
            st = initial_status(co)
            for k in fresh:
                S["staff"][k] = st[k]
        return {"꾸미기": decor(), "소품종류": PROPS, "내소품": my_props(), "회사": co["회사"], "팀장": co["팀장"], "검수직원": co["검수직원"],
                "직원": [{k: s[k] for k in ("id", "이름", "직함", "색", "머리", "안경", "자리", "desc", "tools", "model", "ins", "outs", "tone", "검수받음", "예시")}
                       for s in co["직원"]],
                "staff": S["staff"], "lead": S["lead"], "running": S["running"], "queue": S["queue"],
                "reviews": parse_reviews(co), "approvals": approvals(), "drawers": drawers(co), "buttons": buttons(), "replays": replays(),
                "log": read_jsonl(REC / "업무기록.jsonl", 400), "orders": read_jsonl(REC / "지시.jsonl", 50),
                "last_session": S["last_session"], "claude": S["claude"], "model": MODEL, "now": now()}


# ───────────────────────── 지시 실행 ─────────────────────────
def build_prompt(o, co):
    names = {s["id"]: s["이름"] for s in co["직원"]}
    if o["mode"] == "lead":
        return (o["text"] + "\n\n(사무실 화면에서 팀장에게 보낸 지시입니다. 팀장 규칙대로 직원에게 나눠 맡기고, "
                "끝나면 누구에게 무엇을 맡겼고 결과가 어떤지 다섯 줄 이내로 보고해 주세요.)")
    if o["mode"] == "direct":
        sid = o["staff"]
        return (f"{names.get(sid, sid)} 직원({sid})에게만 아래 일을 맡겨 주세요. 다른 직원은 부르지 말고, "
                f"팀장은 파일을 직접 고치지 마세요. 직원이 끝나면 직원의 보고를 세 줄 이내로 전해 주세요.\n\n지시: {o['text']}")
    b = next(x for x in buttons() if x["id"] == o["button"])
    return b["프롬프트"].replace("{입력}", (o.get("input") or "").strip())


def kill_tree(proc):
    try:
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True)
        else:
            os.killpg(os.getpgid(proc.pid), signal.SIGTERM)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


DENY_KO = [("variable", "변수가 든 명령은 미리 검사할 수 없어 멈춤"), ("multiple operations", "여러 명령을 이은 형태라 멈춤"),
           ("quote", "따옴표 형태를 미리 검사할 수 없어 멈춤"), ("Parser", "명령 형태를 읽지 못해 멈춤"),
           ("approv", "허용 목록 밖의 명령이라 멈춤"), ("Permission prompts", "허용 목록 밖의 명령이라 멈춤")]


def deny_ko(reason):
    for k, v in DENY_KO:
        if k.lower() in (reason or "").lower():
            return v
    return (reason or "권한 없음")[:60]


def run_order(o):
    co = company()
    names = {s["id"]: s["이름"] for s in co["직원"]}
    oid = o["id"]
    t0 = now()
    with LOCK:
        S["running"] = {**o, "started": t0}
        S["queue"] = [x for x in S["queue"] if x["id"] != oid]
    broadcast("order", {"running": S["running"], "queue": S["queue"]})
    who_label = {"lead": "팀장에게", "direct": f"{names.get(o.get('staff'), '')}에게 직접", "button": "업무 단추",
                 "replay": "다시 보기"}[o["mode"]]
    record(oid, "order", "사람", o.get("title") or o.get("text", ""), mode=o["mode"], label=who_label, staff=o.get("staff"))
    if o["mode"] == "replay":
        return replay_order(o, co, t0)
    exe = find_claude()
    if not exe:
        record(oid, "error", "사무실", "이 PC에서 Claude Code를 찾지 못했습니다. VS Code에 Claude Code 확장을 설치하거나 CLAUDE_BIN 환경 변수에 경로를 적으세요.")
        finish(o, t0, None, co, error="Claude Code 없음")
        return
    prompt = build_prompt(o, co)
    cmd = [exe, "-p", "--output-format", "stream-json", "--verbose", "--model", MODEL,
           "--permission-mode", "acceptEdits", "--disable-slash-commands", "--strict-mcp-config"]
    rules = claude_md()
    if rules:
        cmd += ["--append-system-prompt", "다음은 이 폴더의 CLAUDE.md(팀장 운영 규칙)입니다. 그대로 따르세요.\n\n" + rules]
    resumed = bool(o.get("resume") and S["last_session"])
    if resumed:
        cmd += ["--resume", S["last_session"]]
    cmd += ["--allowedTools", *allowed_tools()]
    env = {k: v for k, v in os.environ.items()
           if not (k in ("CLAUDECODE", "ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN") or k.startswith("CLAUDE_CODE_"))}
    env["PYTHONIOENCODING"] = "utf-8"
    kw = {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0)} if os.name == "nt" else {"start_new_session": True}
    proc = subprocess.Popen(cmd, cwd=str(ROOT), stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, **kw)
    S["proc"] = proc
    err = []
    threading.Thread(target=lambda: err.append(proc.stderr.read().decode("utf-8", "replace")), daemon=True).start()
    try:
        proc.stdin.write(prompt.encode("utf-8"))
        proc.stdin.close()
    except OSError:
        pass
    timer = threading.Timer(TIMEOUT_SEC, lambda: (record(oid, "error", "사무실", f"{TIMEOUT_SEC / 60:.0f}분이 넘어 멈췄습니다."), kill_tree(proc)))
    timer.start()
    RUNS.mkdir(parents=True, exist_ok=True)
    raw = open(RUNS / f"{oid}.jsonl", "w", encoding="utf-8")

    def lines():
        for line in proc.stdout:
            s = line.decode("utf-8", "replace")
            raw.write(f"{now():.3f}\t{s}")
            raw.flush()
            yield s
    rd = process(lines(), o, co, t0, live=True)
    proc.wait()
    timer.cancel()
    raw.close()
    if proc.returncode not in (0, None) and not rd.result:
        tail = (err[0] if err else "")[-600:]
        record(oid, "error", "사무실", f"Claude Code가 끝까지 돌지 못했습니다(종료 코드 {proc.returncode}). {tail}")
    finish(o, t0, rd, co, resumed=resumed)


def replay_order(o, co, t0):
    """지난 실행 기록을 시간 비율(speed)대로 다시 흘려 보낸다. Claude를 부르지 않는다."""
    f = OFFICE / o["file"]
    speed = float(o.get("speed") or 20)
    stop = {"v": False}
    S["proc"] = type("Replay", (), {"poll": lambda self: None if not stop["v"] else 0, "pid": 0})()
    S["replay_stop"] = stop
    with LOCK:
        before = {k: dict(v) for k, v in S["staff"].items() if k in {s["id"] for s in co["직원"]}}

    def lines():
        prev = None
        for ln in f.read_text(encoding="utf-8").splitlines():
            if stop["v"]:
                return
            t, _, js = ln.partition("\t")
            try:
                t = float(t)
            except ValueError:
                js, t = ln, prev or 0
            if prev is not None:
                time.sleep(min(max(t - prev, 0) / speed, 2.5))
            prev = t
            yield js
    rd = process(lines(), o, co, t0, live=False)
    finish({**o, "_before": before}, t0, rd, co, replay=True)


def process(lines, o, co, t0, live):
    oid = o["id"]
    reviewer = co["검수직원"]
    names = {s["id"]: s["이름"] for s in co["직원"]}
    need_review = {s["id"]: s["검수받음"] for s in co["직원"]}
    review_name = Path(co["검수기록"]).name
    set_lead(status="일하는 중", doing="지시를 읽는 중", since=t0)
    rd = StreamReader(names.keys())
    n_reviews = len(parse_reviews(co))
    started_at, heads, seen = {}, {}, set()
    for s in lines:
        try:
            ev = json.loads(s)
        except ValueError:
            continue
        # 검수 직원이 검수기록에 쓴 판정 머리줄(다시 보기에서는 이것으로 판정을 읽는다)
        if ev.get("type") == "assistant" and ev.get("subagent_type") == reviewer:
            for c in (ev.get("message") or {}).get("content") or []:
                inp = c.get("input") or {}
                if c.get("type") == "tool_use" and str(inp.get("file_path", "")).replace("\\", "/").endswith(review_name):
                    txt = inp.get("new_string") or inp.get("content") or ""
                    for m in HEAD.finditer(txt):
                        sig = (m.group(1), target_key(m.group(2)), m.group(3))
                        if sig in seen:
                            continue
                        seen.add(sig)
                        rest = txt[m.end():m.end() + 300]
                        ow = re.search(r"담당:\s*([\w-]+)", rest)
                        key = target_key(m.group(2))
                        heads.setdefault(ev.get("agent_id"), []).append(
                            {"label": m.group(1), "key": key, "verdict": m.group(3),
                             "owner": (ow.group(1) if ow else None) or owner_of(key, co["직원"]),
                             "issues": 0 if m.group(3) != "반려" else
                             max(0, len([x for x in txt[m.end():].split("\n## ")[0].splitlines() if x.startswith("|")]) - 2)})
        for kind, d in rd.feed(ev):
            if kind == "session":
                S["claude"] = {"apiKeySource": d["apiKeySource"], "agents": d["agents"], "replay": not live}
                broadcast("claude", S["claude"])
            elif kind == "assign":
                sid = d["staff"]
                started_at[d["task"]] = now()
                set_staff(sid, status="일하는 중", doing=f"받은 일 · {d['desc']}", task=d["desc"])
                record(oid, "assign", "lead", f"{names.get(sid, sid)}에게 {'이어서 ' if d['again'] else ''}맡김 — {d['desc']}",
                       to=sid, prompt=d["prompt"])
            elif kind == "lead":
                set_lead(doing=f"{d['desc'] or '맡기는 중'} → {names.get(d['to'], d['to'] or '')}")
            elif kind == "act":
                w = d["who"]
                label = f"{d['verb']} · {d['file'] or d['detail']}".strip(" ·")
                if w == "lead":
                    set_lead(doing=label)
                else:
                    set_staff(w, status="일하는 중", doing=label)
                record(oid, "file" if d["file"] else "act", w, label, act=d["verb"], file=d["file"], tool=d["tool"])
            elif kind == "say":
                set_lead(doing="생각 정리 중")
            elif kind == "done":
                sid = d["staff"]
                mins = (now() - started_at.get(d["task"], t0)) / 60
                if d["status"] != "completed":
                    set_staff(sid, status="대기", doing="멈춤")
                    record(oid, "done", sid, f"{names.get(sid, sid)} 멈춤({d['status']})")
                    continue
                if sid == reviewer:
                    set_staff(sid, status="끝남", doing="")
                    new = []
                    if live:
                        revs = parse_reviews(co)
                        new = revs[n_reviews:]
                        n_reviews = len(revs)
                    if not new:
                        new = heads.pop(d["task"], [])
                    for r in new:
                        if r["owner"] and r["owner"] in names:
                            set_staff(r["owner"], status="반려됨" if r["verdict"] == "반려" else "끝남",
                                      doing=f"반려 · {r['label']} {Path(r['key']).name}" if r["verdict"] == "반려" else "")
                        record(oid, "review", sid, f"{r['label']} — {r['key']} — {r['verdict']}" +
                               (f" (지적 {r['issues']}건)" if r["issues"] else ""), verdict=r["verdict"], target=r["key"], owner=r["owner"])
                    if live:
                        broadcast("reviews", {"reviews": parse_reviews(co)})
                else:
                    set_staff(sid, status="검수 대기" if need_review.get(sid, True) else "끝남", doing="")
                record(oid, "done", sid, f"{names.get(sid, sid)} 끝냄 · {mins:.1f}분", minutes=round(mins, 2))
                if live:
                    broadcast("drawers", {"drawers": drawers(co)})
            elif kind == "report":
                record(oid, "report", d["staff"], d["text"])
            elif kind == "denied":
                w = d["who"]
                txt = f"권한 거부 · {(d['cmd'] or d['tool'])[:70]} — {deny_ko(d['reason'])}"
                if w != "lead":
                    set_staff(w, doing=f"권한 거부 · {(d['cmd'] or d['tool'])[:40]}")
                record(oid, "denied", w, txt)
    return rd


def finish(o, t0, rd, co, error=None, resumed=False, replay=False):
    oid = o["id"]
    # 끝났는데 «일하는 중»으로 남은 책상 정리
    for sid, v in list(S["staff"].items()):
        if v.get("status") == "일하는 중":
            set_staff(sid, status="검수 대기", doing="")
    if replay:  # 다시 보기는 지난 기록이라 지금 책상 상태를 바꾸지 않는다
        for sid, v in (o.get("_before") or {}).items():
            set_staff(sid, status=v["status"], doing=v.get("doing", ""))
    set_lead(status="대기", doing="", since=None)
    cost = None
    text = error or ""
    if rd and rd.result and not replay:
        cost = rd.result.get("total_cost_usd")
        text = rd.result.get("result") or ""
        if rd.session:
            prev = S["session_cost"].get(rd.session, 0) if resumed else 0
            S["session_cost"][rd.session] = cost or 0
            cost = round((cost or 0) - prev, 4)
            S["last_session"] = rd.session
    mins = (now() - t0) / 60
    row = {"id": oid, "t": t0, "mode": o["mode"], "title": o.get("title"), "text": o.get("text"), "staff": o.get("staff"),
           "button": o.get("button"), "input": o.get("input"), "resume": resumed, "session": rd.session if rd else None,
           "minutes": round(mins, 2), "cost_usd": cost, "result": clean(text[:3000]), "status": "error" if error else "done"}
    if replay:
        row["file"] = o.get("file")
        text = (rd.result.get("result") or "") if rd and rd.result else ""
    append_jsonl(REC / "지시.jsonl", row)
    record(oid, "finish", "lead", f"끝 · {mins:.1f}분" + (f" · ${cost:.2f}(API 정가 환산)" if cost is not None else ""), minutes=round(mins, 2), cost=cost)
    if text and not error:
        record(oid, "result", "lead", text[:1500])
    with LOCK:
        S["running"] = None
        S["proc"] = None
    save_state()
    broadcast("order", {"running": None, "queue": S["queue"], "done": row})
    broadcast("reviews", {"reviews": parse_reviews(co)})
    broadcast("drawers", {"drawers": drawers(co)})


def watch():
    """직원 파일 · 단추 · 꾸미기 파일이 바뀌면 열려 있는 화면을 새로 그리게 한다."""
    def sign():
        fs = list((ROOT / ".claude" / "agents").glob("*.md")) + list((OFFICE / "소품").glob("*.svg")) + \
            [OFFICE / n for n in ("직원표시.json", "업무단추.json", "꾸미기.json")]
        out = []
        for f in fs:
            try:
                out.append((str(f), f.stat().st_mtime_ns))
            except OSError:
                pass
        return sorted(out)
    last = sign()
    while True:
        time.sleep(1)
        cur = sign()
        if cur != last:
            last = cur
            broadcast("reload", {})


def worker():
    while True:
        o = ORDERS.get()
        try:
            run_order(o)
        except Exception as e:  # 한 지시가 실패해도 사무실은 계속 연다
            log("지시 실행 오류", repr(e))
            record(o["id"], "error", "사무실", f"실행 중 오류: {e!r}")
            with LOCK:
                S["running"] = None
            set_lead(status="대기", doing="", since=None)
            broadcast("order", {"running": None, "queue": S["queue"]})


# ───────────────────────── HTTP ─────────────────────────
CTYPE = {".html": "text/html; charset=utf-8", ".htm": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8",
         ".js": "text/javascript; charset=utf-8", ".json": "application/json; charset=utf-8", ".md": "text/plain; charset=utf-8",
         ".csv": "text/plain; charset=utf-8", ".py": "text/plain; charset=utf-8", ".txt": "text/plain; charset=utf-8",
         ".png": "image/png", ".jpg": "image/jpeg", ".svg": "image/svg+xml", ".mp4": "video/mp4",
         ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}


class H(BaseHTTPRequestHandler):
    server_version = "AIOffice/1"

    def log_message(self, *a):
        pass

    def ok_host(self):
        host = (self.headers.get("Host") or "").lower()
        if host not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
            self.send_error(403, "host")
            return False
        return True

    def ok_origin(self):
        org = self.headers.get("Origin")
        if org and org.lower() not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            self.send_error(403, "origin")
            return False
        return True

    def send_json(self, obj, code=200):
        b = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > 100_000:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8") or "{}")
        except ValueError:
            return {}

    def do_GET(self):
        if not self.ok_host():
            return
        u = urlparse(self.path)
        p = unquote(u.path)
        if p in ("/", "/office.html"):
            return self.send_file(OFFICE / "office.html")
        if p == "/api/state":
            return self.send_json(state_payload())
        if p == "/api/events":
            return self.sse()
        if p.startswith("/files/"):
            f = (ROOT / p[len("/files/"):]).resolve()
            if ROOT not in f.parents or ".git" in f.parts or not f.is_file():
                return self.send_error(404)
            return self.send_file(f)
        self.send_error(404)

    def send_file(self, f: Path):
        data = f.read_bytes()
        ct = CTYPE.get(f.suffix.lower(), "application/octet-stream")
        rng = self.headers.get("Range")
        if rng and f.suffix.lower() == ".mp4":
            m = re.match(r"bytes=(\d*)-(\d*)", rng)
            a = int(m.group(1) or 0)
            b = int(m.group(2)) if m.group(2) else len(data) - 1
            part = data[a:b + 1]
            self.send_response(206)
            self.send_header("Content-Range", f"bytes {a}-{a + len(part) - 1}/{len(data)}")
            data = part
        else:
            self.send_response(200)
        self.send_header("Content-Type", ct)
        self.send_header("Accept-Ranges", "bytes")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def sse(self):
        q = queue.Queue(maxsize=2000)
        CLIENTS.append(q)
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Connection", "keep-alive")
        self.end_headers()
        try:
            self.wfile.write(b"retry: 2000\n\n")
            self.wfile.flush()
            while True:
                try:
                    msg = q.get(timeout=15)
                    self.wfile.write(f"data: {msg}\n\n".encode("utf-8"))
                except queue.Empty:
                    self.wfile.write(b": ping\n\n")
                self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
            pass
        finally:
            if q in CLIENTS:
                CLIENTS.remove(q)

    def do_POST(self):
        if not (self.ok_host() and self.ok_origin()):
            return
        p = urlparse(self.path).path
        b = self.body()
        if p == "/api/order":
            return self.order(b)
        if p == "/api/stop":
            proc = S.get("proc")
            if (S.get("running") or {}).get("mode") == "replay":
                S["replay_stop"]["v"] = True
                return self.send_json({"ok": True})
            if proc and proc.poll() is None:
                kill_tree(proc)
                return self.send_json({"ok": True})
            return self.send_json({"ok": False, "why": "돌고 있는 지시가 없습니다"})
        if p == "/api/approve":
            return self.approve(b)
        if p == "/api/decor":
            with LOCK:
                write_json(OFFICE / "꾸미기.json", clean_decor(b.get("꾸미기")))
            return self.send_json({"ok": True})
        if p == "/api/staff":
            return self.edit_staff(b)
        self.send_error(404)

    def edit_staff(self, b):
        """꾸미기에서 고친 직원의 이름 · 직함 · 색 · 머리 모양 · 안경 → 직원표시.json"""
        sid = b.get("id")
        if sid not in {s["id"] for s in company()["직원"]}:
            return self.send_json({"ok": False, "why": "없는 직원입니다"}, 400)
        with LOCK:
            disp = load_json(OFFICE / "직원표시.json", {})
            rows = disp.setdefault("직원", [])
            row = next((x for x in rows if x.get("id") == sid), None)
            if row is None:
                row = {"id": sid}
                rows.append(row)
            for k, n in (("이름", 12), ("직함", 24)):
                if str(b.get(k) or "").strip():
                    row[k] = str(b[k]).strip()[:n]
            if HEX.match(str(b.get("색") or "")):
                row["색"] = b["색"]
            if b.get("머리") in HAIRS:
                row["머리"] = b["머리"]
            if "안경" in b:
                row["안경"] = bool(b["안경"])
            write_json(OFFICE / "직원표시.json", disp)
        return self.send_json({"ok": True})

    def order(self, b):
        co = company()
        mode = b.get("mode")
        text = (b.get("text") or "").strip()[:2000]
        o = {"id": datetime.now().strftime("%Y%m%d-%H%M%S-") + f"{int(now() * 1000) % 1000:03d}", "mode": mode,
             "text": text, "resume": bool(b.get("resume")), "queued": now()}
        if mode == "lead":
            if not text:
                return self.send_json({"ok": False, "why": "지시를 적어 주세요"}, 400)
            o["title"] = text[:80]
        elif mode == "direct":
            sid = b.get("staff")
            if sid not in {s["id"] for s in co["직원"]} or not text:
                return self.send_json({"ok": False, "why": "직원과 지시를 골라 주세요"}, 400)
            o["staff"] = sid
            o["title"] = f"{next(s['이름'] for s in co['직원'] if s['id'] == sid)}에게 · {text[:60]}"
        elif mode == "button":
            bt = next((x for x in buttons() if x.get("id") == b.get("button")), None)
            if not bt:
                return self.send_json({"ok": False, "why": "없는 단추입니다"}, 400)
            if bt.get("입력") and not (b.get("input") or "").strip():
                return self.send_json({"ok": False, "why": f"{bt['입력']['이름']}을 적어 주세요"}, 400)
            o.update(button=bt["id"], staff=bt.get("담당"), input=(b.get("input") or "").strip()[:100],
                     title=bt["이름"] + (f" · {b.get('input')}" if bt.get("입력") else ""))
            o["text"] = o["title"]
        elif mode == "replay":
            f = (OFFICE / (b.get("file") or "")).resolve()
            if (OFFICE / "기록" / "지난실행").resolve() not in f.parents or not f.is_file():
                return self.send_json({"ok": False, "why": "없는 기록입니다"}, 400)
            o.update(file=str(f.relative_to(OFFICE)).replace("\\", "/"), speed=float(b.get("speed") or 20),
                     title=f"지난 실행 다시 보기 · {f.stem}")
            o["text"] = o["title"]
        else:
            return self.send_json({"ok": False, "why": "mode"}, 400)
        with LOCK:
            S["queue"].append(o)
        ORDERS.put(o)
        broadcast("order", {"running": S["running"], "queue": S["queue"]})
        return self.send_json({"ok": True, "id": o["id"], "position": len(S["queue"]) + (1 if S["running"] else 0)})

    def approve(self, b):
        key = (b.get("target") or "").strip()
        dec = b.get("decision")
        if not key or dec not in ("승인", "보류"):
            return self.send_json({"ok": False, "why": "대상과 결정을 골라 주세요"}, 400)
        revs = [r for r in parse_reviews() if r["key"] == key]
        row = {"t": now(), "target": key, "decision": dec, "note": (b.get("note") or "").strip()[:300],
               "last_review": revs[-1]["label"] + " · " + revs[-1]["verdict"] if revs else None, "by": "사람"}
        append_jsonl(REC / "승인.jsonl", row)
        record(None, "approve", "사람", f"결재 {dec} — {key}" + (f" · {row['note']}" if row["note"] else ""), target=key, decision=dec)
        broadcast("approvals", {"approvals": approvals()})
        return self.send_json({"ok": True})


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    REC.mkdir(parents=True, exist_ok=True)
    RUNS.mkdir(parents=True, exist_ok=True)
    load_state()
    co = company()
    exe = find_claude()
    threading.Thread(target=worker, daemon=True).start()
    threading.Thread(target=watch, daemon=True).start()
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), H)
    srv.daemon_threads = True
    print("=" * 60)
    print(f" AI 사무실 · {co['회사']}")
    print(f" 직원 {len(co['직원'])}명: " + (", ".join(s["이름"] for s in co["직원"]) or "아직 없음 — 직원 파일을 .claude/agents 에 넣으면 책상이 생깁니다"))
    print(f" Claude Code: {'찾음' if exe else '찾지 못함 — VS Code에 Claude Code 확장을 설치하세요'}")
    print(f" 모델: {MODEL} · 한 번에 한 지시 · 지시마다 새 대화")
    print(f" 브라우저에서 http://127.0.0.1:{PORT}/  (끄려면 이 창에서 Ctrl+C)")
    print("=" * 60, flush=True)
    if "--no-browser" not in sys.argv and not os.environ.get("OFFICE_NO_BROWSER"):
        import webbrowser
        threading.Timer(0.8, lambda: webbrowser.open(f"http://127.0.0.1:{PORT}/")).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
