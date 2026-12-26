"""재생용 데모 만들기.

사무실 화면(office.html)을 서버 없이 보여 주려고 두 가지를 미리 만들어 둔다.
  demo/state.json   사무실을 연 순간의 화면 상태(/api/state 의 응답)
  demo/replay.json  '지난 실행 다시 보기'가 서버에서 흘려 보내는 이벤트와 그 시각
  demo/index.html   office.html + 서버 대신 이 둘을 쓰는 얇은 코드

서버의 replay_order() 를 그대로 돌리되, 시계와 sleep 만 가짜로 바꿔서 기다리지 않고 이벤트를 모은다.
기록 폴더는 임시 폴더로 돌려 놓아서 실제 업무기록은 건드리지 않는다. Claude 는 부르지 않는다.
실행: python 작업/데모_만들기.py
"""
import copy
import importlib.util
import json
import sys
import tempfile
import time as real_time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OFFICE = ROOT / "사무실"
OUT = ROOT / "demo"
SAMPLE = "출시패키지_지시한줄_30분.jsonl"

spec = importlib.util.spec_from_file_location("office_server", OFFICE / "server.py")
srv = importlib.util.module_from_spec(spec)
spec.loader.exec_module(srv)

# ── 가짜 시계 · 기록 폴더 · 방송 ──
VT = [0.0]
EVENTS = []
tmp = Path(tempfile.mkdtemp())
srv.REC = tmp / "기록"
srv.RUNS = srv.REC / "실행"
srv.now = lambda: VT[0]


class FakeTime:
    @staticmethod
    def sleep(s):
        VT[0] += s

    @staticmethod
    def time():
        return VT[0]

    strftime = staticmethod(real_time.strftime)


srv.time = FakeTime


def capture(kind, data):
    EVENTS.append({"t": round(VT[0], 3), "m": {"kind": kind, **data}})


srv.broadcast = capture

# ── 1) 사무실을 연 순간의 상태 ──
srv.load_state()
snap = srv.state_payload()
snap["now"] = 0
snap["claude"] = None
snap["log"] = []
snap["orders"] = []
snap["running"] = None
snap["queue"] = []
snap = json.loads(json.dumps(snap, ensure_ascii=False))

# ── 2) 지난 실행을 다시 보기 ──
f = OFFICE / "기록" / "지난실행" / SAMPLE
o = {"id": "demo", "mode": "replay", "file": f"기록/지난실행/{SAMPLE}", "speed": 20.0, "queued": 0,
     "title": f"지난 실행 다시 보기 · {f.stem}"}
o["text"] = o["title"]
EVENTS.clear()
VT[0] = 0.0
srv.S["queue"] = []
srv.run_order(o)
length = round(VT[0], 1)

OUT.mkdir(exist_ok=True)
(OUT / "state.json").write_text(json.dumps(snap, ensure_ascii=False), encoding="utf-8")
(OUT / "replay.json").write_text(json.dumps({"length": length, "events": EVENTS}, ensure_ascii=False), encoding="utf-8")
print("이벤트", len(EVENTS), "개 · 재생 길이", length, "초")

# ── 3) index.html = office.html + 데모용 얇은 코드 ──
SHIM = r"""<script>
/* 재생용 데모: 서버 대신 demo/state.json 과 demo/replay.json 을 쓴다. Claude 는 부르지 않는다. */
(function () {
  const realFetch = window.fetch.bind(window);
  const T = {subs: [], timers: [], next: 0, off: 0, playing: false, R: null};
  let stateP = null, replayP = null;
  const reply = (o) => new Response(JSON.stringify(o), {status: 200, headers: {"Content-Type": "application/json"}});
  const getState = () => stateP || (stateP = realFetch("state.json").then(r => r.json()));
  const getReplay = () => replayP || (replayP = realFetch("replay.json").then(r => r.json()));
  const rebase = (v, off) => {
    if (Array.isArray(v)) return v.map(x => rebase(x, off));
    if (v && typeof v === "object") {
      const o = {};
      for (const k in v) o[k] = (["since", "started", "t"].includes(k) && typeof v[k] === "number") ? v[k] + off : rebase(v[k], off);
      return o;
    }
    return v;
  };
  const deliver = (m) => T.subs.forEach(s => s.onmessage && s.onmessage({data: JSON.stringify(m)}));
  const fire = (i) => { T.next = i + 1; deliver(rebase(T.R.events[i].m, T.off)); if (i === T.R.events.length - 1) T.playing = false; };
  const play = async () => {
    T.R = await getReplay(); T.off = Date.now() / 1000; T.next = 0; T.playing = true;
    T.R.events.forEach((e, i) => T.timers.push(setTimeout(() => fire(i), e.t * 1000)));
  };
  const stop = () => {   // 멈추면 남은 이벤트를 한꺼번에 흘려 책상 상태를 끝 모습으로 맞춘다
    T.timers.forEach(clearTimeout); T.timers = [];
    for (let i = T.next; T.R && i < T.R.events.length; i++) fire(i);
    T.playing = false;
  };
  window.fetch = function (url, opts) {
    const u = String((url && url.url) || url);
    if (u === "/api/state") return getState().then(s => reply({...s, now: Date.now() / 1000}));
    if (!u.startsWith("/api/")) return realFetch(url, opts);
    const body = (() => { try { return JSON.parse(opts.body); } catch (e) { return {}; } })();
    if (u === "/api/order") {
      if (body.mode !== "replay") return Promise.resolve(reply({ok: false, why: "데모에서는 지시를 실행하지 않습니다. 아래 '지난 실행 다시 보기'를 눌러 보세요"}));
      if (T.playing) return Promise.resolve(reply({ok: false, why: "이미 재생 중입니다"}));
      play();
      return Promise.resolve(reply({ok: true, position: 1}));
    }
    if (u === "/api/stop") { stop(); return Promise.resolve(reply({ok: true})); }
    if (u === "/api/approve") return Promise.resolve(reply({ok: false, why: "데모에서는 결재가 저장되지 않습니다"}));
    return Promise.resolve(reply({ok: true}));   // 꾸미기 · 직원 고치기는 이 화면 안에서만 바뀐다
  };
  window.EventSource = class {
    constructor() { T.subs.push(this); setTimeout(() => this.onopen && this.onopen({}), 0); }
    close() { T.subs = T.subs.filter(s => s !== this); }
  };
})();
</script>
"""
BANNER = ('<div style="position:fixed;left:50%;bottom:14px;transform:translateX(-50%);z-index:99;background:#2B1E16;color:#F4EDE3;'
          'padding:8px 16px;border-radius:999px;font:13px/1.4 Pretendard,system-ui,sans-serif;box-shadow:0 4px 18px #0006">'
          '재생용 데모 · 저장된 실행 기록을 다시 보여 줍니다. 직원을 시키거나 결재할 수는 없습니다 · 가상 데이터'
          ' · <a href="../" style="color:#F2A65A">소개 페이지</a></div>')

html = (OFFICE / "office.html").read_text(encoding="utf-8")
assert html.count("<body>") == 1 and html.count("<script>") == 1
# 이 PC 사무실에서만 쓰는 얼굴 그림 덧그리기는 데모에서 뺀다(얼굴 파일은 올리지 않으므로 기본 아바타가 보인다)
FACE = ('${p.id ? `<image href="/files/${encodeURIComponent("사무실")}/${encodeURIComponent("얼굴")}/'
        '${encodeURIComponent(p.id)}.png" x="0" y="0" width="100" height="100" preserveAspectRatio="xMidYMid slice"/>` : ""}')
assert html.count(FACE) == 1
html = html.replace(FACE, "")
html = html.replace("<body>", "<body>\n" + BANNER, 1).replace("<script>", SHIM + "<script>", 1)
(OUT / "index.html").write_text(html, encoding="utf-8")
print("demo/index.html", len(html), "bytes")
