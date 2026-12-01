"""메일 은하 — 통계 화면에서 여는 '지난 메일 흐름 다시 보기'(/stats/galaxy).

사람은 별, 메일은 보낸 사람에서 받는 사람으로 나는 빛줄기, 내 답을 기다리는
스레드는 내 둘레를 도는 혜성이다. **재미를 위한 화면이다** — 새 정보를 만들지
않는다. 혜성은 주간 보고의 '내 차례'와 같은 판정(actions.classify_threads 의
REQUIRED)이고, 나머지는 메일 머리글(보낸 사람·받는 사람·시각·제목)뿐이다. AI 호출 없음.

- build()   요청 때마다 DB 에서 만드는 JSON. 따로 저장하는 것이 없다.
- JS        /galaxy.js 자산(web._JS_ASSETS). WebGL2, 외부 라이브러리 없음.
- CSS       web._page_wide 의 extra_css.

규모: 하루 200통(30일 6천 통, 90일 1만 8천 통)을 기준으로 잡았다. 한 응답은
MAX_MAILS 통까지이고 넘으면 최근 것만 싣되 그 사실을 화면에 적는다(조용히 자르지
않는다). 기간을 안 고르면 AUTO_MAX 통을 넘지 않는 가장 긴 기간을 고른다 — 재생은
길어야 2분이라, 그보다 많으면 빛줄기가 겹쳐 읽히지 않는다.
"""
from __future__ import annotations

import collections
import math
import random
import zlib
from datetime import datetime, timedelta

from . import actions, report

SPANS = (7, 14, 30, 90)     # 고를 수 있는 기간(일)
AUTO_MAX = 3000             # 기간 자동 선택의 상한(통)
MAX_MAILS = 20000           # 한 응답에 싣는 메일 상한
TOP_PEOPLE = 48             # 이름을 달고 별로 서는 사람 수
RIM_SLOTS = 64              # 테두리 자리 수 — 별이 못 된 사람은 주소로 정해지는 자리에 묶인다
MAX_WAIT = 60               # 혜성 상한
OLD_LIST = 100              # 묵어서 안 그린 요청을 카드 목록에 싣는 상한
LINKS_PER = 3               # 배치용 이웃 선 — 사람마다 가장 가까운 몇 명까지
LINK_FLOOR = 1.0            # 이웃으로 치는 최소 몫(둘이 주고받은 메일 한 통 = 1)
PAIR_CAP = 12               # 한 메일에서 쌍을 세는 사람 수 상한(쌍은 제곱으로 는다) — 넘으면 고르게 뽑는다

def _split(s: str) -> list[str]:
    return [a.strip().lower() for a in (s or "").split(";") if a.strip()]


def _dt(iso: str) -> datetime:
    return datetime.fromisoformat((iso or "")[:19])


def _links(pair: dict) -> list[list]:
    """배치용 이웃 선 — 사람마다 가장 가까운 LINKS_PER 명을 꼽는다. 한쪽만 꼽아도 선이라
    여럿에게 꼽힌 사람의 선은 LINKS_PER 보다 많다.

    전체에서 센 쌍 상위 N개를 쓰면 상위 사람들끼리만 전부 이어져 한 덩어리가 된다.
    사람마다 꼽으면 덩어리가 여럿으로 갈린다. 세기는 1~8(화면의 용수철 세기).
    """
    best: dict = collections.defaultdict(list)
    for (a, b), w in pair.items():
        if w >= LINK_FLOOR - 1e-9:                # 1/6 을 여섯 번 더하면 0.9999999999999999 다
            best[a].append((w, b))
            best[b].append((w, a))
    keep = set()
    for a, lst in best.items():
        for _, b in sorted(lst, reverse=True)[:LINKS_PER]:
            keep.add((min(a, b), max(a, b)))
    top = max((pair[k] for k in keep), default=1.0)
    return [[a, b, round(1 + 7 * math.sqrt(pair[(a, b)] / top), 2)] for a, b in sorted(keep)]


def _named(i, first_rim: int) -> int:
    """이름 있는 별의 번호만 — 테두리 자리('그 밖 N명')와 모르는 주소는 0(이름을 안 붙인다)."""
    return i if i and i < first_rim else 0


def pick_days(store, end: datetime) -> int:
    """기간을 안 골랐을 때 — AUTO_MAX 통을 넘지 않는 가장 긴 기간(30·14·7일).

    90일은 자동으로 고르지 않는다(직접 골라야 열린다). 7일도 넘치면 7일이다 —
    그보다 짧게 자르면 주말이 통째로 빠져 '한 주의 흐름'이 안 보인다.
    """
    for d in (30, 14):
        n = store.db.execute(
            "SELECT COUNT(*) FROM messages WHERE gone_at IS NULL AND sent_on >= ?",
            ((end - timedelta(days=d)).isoformat(timespec="seconds"),)).fetchone()[0]
        if n <= AUTO_MAX:
            return d
    return 7


def build(store, cfg, days: int | None = None, today: str | None = None) -> dict:
    """은하 한 장의 자료. 그대로 JSON 으로 나간다.

    nodes  [0] 은 나. 그 뒤로 이 기간에 나와 오간 사람(나에게 썼거나 내가 쓴 상대)을
           많이 오간 순으로 TOP_PEOPLE 명. 거기 못 든 사람(꼬리)은 **테두리 자리**
           (oth, 최대 RIM_SLOTS 개)에 흩는다 — 자리는 주소로 정해져 같은 사람은 늘
           같은 곳에서 보낸다. 한 별에 모으면 한두 통씩 보낸 수백 명이 '가장 많이
           보내는 한 사람'으로 보인다(2026-12-01). 받는 사람 칸에만 스친 주소는
           나와 오간 사람이 아니라 세지도 그리지도 않는다.
    mails  [분(첫 메일부터), 보낸 별, [받는 별], [참조 별], 제목(, 상대 이름)] — 시각순.
           제목은 화면 오른쪽 위 한 줄 소식에 뜨는 것(내가 보냈거나 나를 받는
           사람으로 지목한 메일)만 싣는다 — 나머지는 빈 문자열(응답 크기). 그 메일의
           상대가 테두리 자리면 이름을 여섯째 칸에 싣는다(자리 이름은 '그 밖 N명'이라
           한 줄 소식에 쓸 수 없다). 받은 메일인데 받는 사람·참조 칸에 내 주소가
           없으면(배포 목록·숨은 참조) 나를 참조 칸에 넣는다 — 내 메일함에 들어온
           메일은 나에게 온 메일이다(통계의 '받은 메일'과 같은 기준).
    obs    화면의 ?fps=1 계기에 찍는 관측값(별 수, 꼬리의 몫, 내 주소 없는 수신 등).
    wait   내 답을 기다리는 스레드 = 공통 판정기의 REQUIRED 중 review.queue_max_days
           (기본 21일) 안의 것(최대 MAX_WAIT). 더 묵어 뺀 수는 wait_old, 그 목록은
           wait_old_list(내 별의 카드에서 펼쳐 하나씩 '처리함'으로 내린다).
    links  같은 메일에 함께 나온 사람 쌍(배치용) — 사람마다 가장 가까운 LINKS_PER 명.

    기준 시각은 통계와 같이 **마지막 메일**이다(오늘이 아니다) — 며칠 동기화를
    쉬었어도 빈 화면이 되지 않는다. 숨긴 스레드와 Outlook 에서 사라진 메일은 뺀다.
    """
    db = store.db
    me = (cfg.my_names or ["나"])[0] or "나"
    last = db.execute(
        "SELECT MAX(sent_on) FROM messages WHERE gone_at IS NULL").fetchone()[0]
    if not last:
        return {"nodes": [{"n": me}], "mails": [], "wait": [], "links": [],
                "t0": "", "days": days or 30, "cut": 0, "wait_more": 0,
                "wait_old": 0, "wait_days": 0, "wait_old_list": [],
                "rim": RIM_SLOTS, "obs": {}}
    end = _dt(last)
    if days not in SPANS:
        days = pick_days(store, end)
    start = (end - timedelta(days=days)).isoformat(timespec="seconds")
    deny = store.hidden_thread_ids()
    # 최신부터 MAX_MAILS+1 통 — 넘쳤는지 알려면 한 통 더 읽어야 한다.
    rows = db.execute(
        "SELECT thread_id, subject, sender_name, sender_addr, to_addrs, cc_addrs, "
        "sent_on, is_sent FROM messages WHERE gone_at IS NULL AND sent_on >= ? "
        "ORDER BY sent_on DESC, id DESC LIMIT ?", (start, MAX_MAILS + 1)).fetchall()
    cut = len(rows) > MAX_MAILS
    rows = [r for r in reversed(rows[:MAX_MAILS]) if r["thread_id"] not in deny]
    mine = {a.lower() for a in cfg.my_addresses}

    vol: collections.Counter = collections.Counter()   # 머리글에 나온 횟수(받는 사람 칸 포함)
    got: collections.Counter = collections.Counter()   # 이 사람에게서 받은 통수
    gave: collections.Counter = collections.Counter()  # 내가 이 사람을 받는 사람으로 보낸 통수
    talked: set[str] = set()
    parsed = []
    for r in rows:
        s = (r["sender_addr"] or "").lower()
        to, cc = _split(r["to_addrs"]), _split(r["cc_addrs"])
        parsed.append((r, s, to, cc))
        if r["is_sent"] or s in mine:             # 아래 node() 와 같은 기준 — 내 주소면 내가 보낸 것
            for a in to:
                if a not in mine:
                    talked.add(a)
                    gave[a] += 1
        elif s and s not in mine:
            vol[s] += 1
            got[s] += 1
            talked.add(s)
        for a in to + cc:
            if a not in mine:
                vol[a] += 1
    # 별의 순위와 거리는 **인물 화면의 교류 강도**와 같은 공식이다(report.intensity —
    # 받은 통수 × 1 + 내가 보낸 통수 × 0.5). 창만 다르다: 인물 화면은 최근 26주, 여기는
    # 재생하는 기간. 공식을 고치면 두 화면이 함께 바뀐다(사용자 지정, 2026-12-01).
    # 머리글에 나온 횟수로 뽑으면, 참조가 많은 메일함에서는 참조 줄 단골이 자리를 차지하고
    # 정작 많이 보내는 주소가 꼬리로 밀린다 — 가상 메일함에서 152통 보낸 주소가 꼬리,
    # 12통 오간 사람이 별이었다.
    ex = {a: report.intensity(got[a], gave[a], "", "") for a in talked}
    people = sorted(talked, key=lambda a: (-ex[a], -vol[a], a))
    keep, tail = people[:TOP_PEOPLE], people[TOP_PEOPLE:]
    idx = {a: i + 1 for i, a in enumerate(keep)}
    names: dict[str, str] = {}

    def name_of(addr: str) -> str:
        if addr not in names:
            names[addr] = store.person_name(addr) or addr.split("@")[0]
        return names[addr]

    nodes: list[dict] = [{"n": me}]
    for a in keep:
        nodes.append({"n": name_of(a), "a": a, "w": ex[a],
                      "bot": 1 if cfg.is_noise_sender_hard(a) else 0})
    # 꼬리 — 테두리 자리. crc32 는 실행마다 같다(hash() 는 프로세스마다 달라 자리가 튄다).
    first_rim = len(nodes)
    slot = {a: zlib.crc32(a.encode("utf-8")) % RIM_SLOTS for a in tail}
    crowd = collections.Counter(slot.values())
    at = {k: first_rim + i for i, k in enumerate(sorted(crowd))}
    for k in sorted(crowd):
        nodes.append({"n": f"그 밖 {crowd[k]}명", "oth": 1, "k": k, "c": crowd[k]})
    for a, k in slot.items():
        idx[a] = at[k]

    def node(addr: str, sent: bool = False):
        if sent or addr in mine:
            return 0
        return idx.get(addr)                      # 나와 오간 적 없는 주소는 None — 안 그린다

    t_first = _dt(rows[0]["sent_on"]) if rows else end
    mails: list[list] = []
    pair: dict = collections.defaultdict(float)
    pick = random.Random(0)                       # 씨앗 고정 — 같은 메일함이면 같은 이웃
    n_recv = n_tail = n_noaddr = 0
    for r, s_addr, to_a, cc_a in parsed:
        s = node(s_addr, bool(r["is_sent"]))
        if s is None:
            continue
        to = [x for x in dict.fromkeys(node(a) for a in to_a)
              if x is not None and x != s]
        cc = [x for x in dict.fromkeys(node(a) for a in cc_a)
              if x is not None and x != s and x not in to]
        if s != 0:
            n_recv += 1
            n_tail += s >= first_rim
            if 0 not in to and 0 not in cc:       # 배포 목록·숨은 참조 — 그래도 나에게 온 메일
                cc.append(0)
                n_noaddr += 1
        if not to and not cc:
            continue
        shown = s == 0 or 0 in to                 # 한 줄 소식에 뜨는 메일만 제목을 싣는다
        row = [int((_dt(r["sent_on"]) - t_first).total_seconds() // 60),
               s, to, cc, (r["subject"] or "")[:60] if shown else ""]
        if shown and s >= first_rim:
            row.append(name_of(s_addr))
        elif s == 0 and to and to[0] >= first_rim:
            row.append(name_of(next(a for a in to_a if node(a) == to[0])))
        mails.append(row)
        # 이웃 관계 — 한 메일에 함께 나온 사람끼리. k 명이 함께면 한 쌍의 몫은 1/(k-1):
        # 둘이 주고받은 메일은 강한 증거, 15명 참조 메일은 약한 증거다. 그냥 세면 참조가
        # 많은 메일함에서 상위 사람들이 전부 서로 이웃이 되어 한쪽에 뭉친다.
        ppl = sorted({x for x in [s] + to + cc if x and x < first_rim})
        k = len(ppl)
        if k > 1:
            share = 1.0 / (k - 1)
            if k > PAIR_CAP:
                # 앞에서부터 자르면 순위 낮은 사람이 긴 참조 줄에서 늘 빠지고, 이어진
                # 구간을 돌려 뽑으면 '순위가 가까운 사람'끼리만 이웃이 된다(독립 검토에서
                # 나옴). 고르게 뽑고, 뽑힐 확률만큼 몫을 키워 기대값을 그대로 둔다.
                ppl = sorted(pick.sample(ppl, PAIR_CAP))
                share *= k * (k - 1) / (PAIR_CAP * (PAIR_CAP - 1))
            for i, a in enumerate(ppl):
                for b in ppl[i + 1:]:
                    pair[(a, b)] += share

    # 혜성 — 주간 보고의 '내 차례'와 **같은 판정기**를 쓴다(actions.classify_threads 의
    # REQUIRED). 따로 세면 화면마다 숫자가 갈린다. 숨김·수동 해제(✕)는 판정기가 이미
    # NONE 으로 내린다. 그중 **너무 오래 묵은 것은 그리지 않는다** — 주간 보고의 '내 차례'
    # (개입 큐)와 같은 상한(review.queue_max_days, 기본 21일, 0 = 상한 없음)이다. 석 달 전
    # 요청이 계속 내 둘레를 돌면 지금 살아 있는 공이 묻힌다(사용자 지적, 2026-12-01).
    # 판정을 바꾸는 것이 아니라 이 그림에서만 내린다. (스레드 화면에는 이 판정의 표시가
    # 없다 — 2026-07-30 에 걷어냈다. 처음에 '요청 칩과 같다'고 적은 것은 틀린 서술이었다.)
    # 조용히 빼지 않는다: 뺀 수를 wait_old 로 싣고 화면이 적는다.
    max_days = actions.stale_days(cfg)
    req = actions.waiting(store, cfg, today)      # CLI `waiting` 과 같은 목록
    n_all = len(req)
    old = [w for w in req if max_days > 0 and w["days"] > max_days]
    req = [w for w in req if not (max_days > 0 and w["days"] > max_days)]
    # 나를 지목했거나 내가 끼어 있는 것 먼저, 그다음 최근 것 — 상한에서 잘리는 쪽은 묵은 단체 요청.
    req.sort(key=lambda w: (not w["hot"], w["days"]))
    wait = []
    for w in req[:MAX_WAIT]:
        act = w["act"]
        try:
            # 요청이 이 기간보다 먼저 왔으면 -1 — 재생 첫 장면부터 떠 있다.
            m = max(-1, int((_dt(act.sent_on) - t_first).total_seconds() // 60))
        except ValueError:
            m = -1
        wait.append({"tid": w["tid"], "src": act.source_id,
                     "s": (act.subject or "")[:60], "m": m, "d": w["days"],
                     "p": _named(node((act.sender_addr or "").lower()), first_rim),
                     "hot": 1 if w["hot"] else 0})
    # 묵어서 안 그린 것 — 내 별의 카드에서 펼쳐 하나씩 처리한다(가까운 것부터, 상한 OLD_LIST).
    old_list = [{"tid": w["tid"], "src": w["act"].source_id,
                 "s": (w["act"].subject or "")[:60], "d": w["days"],
                 "who": w["act"].sender_name or (w["act"].sender_addr or "").split("@")[0]}
                for w in old[:OLD_LIST]]

    return {
        "nodes": nodes, "mails": mails, "wait": wait,
        "links": _links(pair),
        "t0": t_first.isoformat(timespec="minutes"), "days": days,
        "cut": MAX_MAILS if cut else 0, "wait_more": max(0, len(req) - MAX_WAIT),
        "wait_old": n_all - len(req), "wait_days": max_days, "wait_old_list": old_list,
        "rim": RIM_SLOTS,
        # 관측값 — 남의 메일함에서 "별이 모자란가"를 추측하지 않고 이 숫자로 정한다.
        "obs": {"stars": len(keep), "tail": len(tail), "tail_mails": n_tail, "recv": n_recv,
                "noaddr": n_noaddr, "passers": len(set(vol) - talked),
                "handled": len(actions.dismissed(store))},
    }


CSS = """
/* 메일 은하 — 캔버스 위 표시층. 밤하늘 한 가지 색계로 고정(테마와 무관). */
#gx-root { position: relative; width: 100%; height: 100%; min-height: 420px; overflow: hidden;
  background: #06070c; color: #e9edf5; font-size: 13px; line-height: 1.45;
  -webkit-user-select: none; user-select: none; }
#gx-root[data-fixed] { position: fixed; left: 0; right: 0; bottom: 0; top: 48px; height: auto; z-index: 1; }
#gx-root .gx-cv { position: absolute; inset: 0; width: 100%; height: 100%; display: block;
  touch-action: none; cursor: grab; outline: none; }
#gx-root .gx-cv:focus-visible { box-shadow: inset 0 0 0 2px #7fb2ff; }
#gx-root .gx-labels { position: absolute; inset: 0; pointer-events: none; overflow: hidden; }
#gx-root .gx-lb { position: absolute; left: 0; top: 0; white-space: nowrap; font-size: 12px;
  color: #e6ecf6; text-shadow: 0 0 6px #000, 0 0 2px #000; will-change: transform; }
#gx-root .gx-lb.me { color: #ffd98a; font-weight: 700; font-size: 13px; }
#gx-root .gx-lb.bot { color: #8e97ab; font-size: 11px; }
#gx-root .gx-hud { position: absolute; left: 20px; top: 16px; pointer-events: none; }
#gx-root .gx-back { display: inline-block; margin-bottom: 6px; color: #aab4c8; font-size: 12.5px;
  text-decoration: none; pointer-events: auto; }
#gx-root .gx-back:hover { color: #fff; text-decoration: underline; }
#gx-root .gx-fps { margin-top: 4px; color: #7f8aa3; font-size: 11.5px; font-variant-numeric: tabular-nums; }
#gx-root .gx-date { font-size: 26px; font-weight: 700; letter-spacing: -.01em; color: #fff;
  font-variant-numeric: tabular-nums; text-shadow: 0 0 12px rgba(0,0,0,.8); }
#gx-root .gx-sub { margin-top: 2px; color: #aab4c8; font-variant-numeric: tabular-nums; }
#gx-root .gx-ticker { position: absolute; right: 20px; top: 18px; width: min(360px, 44%);
  display: flex; flex-direction: column; gap: 5px; pointer-events: none; text-align: right; }
#gx-root .gx-tk { color: #c5cedd; font-size: 12px; overflow: hidden; text-overflow: ellipsis;
  white-space: nowrap; animation: gx-fade 7s linear forwards; text-shadow: 0 0 6px #000; }
#gx-root .gx-tk b { color: #ffb37e; font-weight: 600; margin-right: 8px; }
#gx-root .gx-tk.out b { color: #7fd8ff; }
#gx-root .gx-tk.new { color: #ffd98a; font-weight: 600; }
@keyframes gx-fade { 0% { opacity: 0; } 6% { opacity: 1; } 60% { opacity: .8; } 100% { opacity: 0; } }
#gx-root .gx-legend { position: absolute; left: 20px; bottom: 78px; display: flex;
  flex-direction: column; gap: 3px; color: #aab4c8; font-size: 12px; pointer-events: none; }
#gx-root .gx-dot { display: inline-block; width: 8px; height: 8px; border-radius: 50%;
  margin-right: 8px; background: currentColor; box-shadow: 0 0 7px currentColor; }
#gx-root .gx-bar { position: absolute; left: 20px; right: 20px; bottom: 16px; display: flex;
  align-items: center; gap: 12px; padding: 8px 12px; background: rgba(14,17,26,.74);
  border: 1px solid rgba(255,255,255,.11); border-radius: 10px; }
#gx-root .gx-play { flex: 0 0 auto; width: 34px; height: 30px; padding: 0; border-radius: 7px;
  border: 1px solid rgba(255,255,255,.2); background: rgba(255,255,255,.07); color: #fff;
  font-size: 13px; line-height: 1; cursor: pointer; }
#gx-root .gx-play:hover { background: rgba(255,255,255,.16); border-color: rgba(255,255,255,.4); color: #fff; }
#gx-root .gx-play:focus-visible, #gx-root .gx-sel:focus-visible, #gx-root .gx-rng:focus-visible,
#gx-root .gx-x:focus-visible, #gx-root .gx-go:focus-visible, #gx-root .gx-back:focus-visible { outline: 2px solid #7fb2ff; outline-offset: 2px; }
#gx-root .gx-track { position: relative; flex: 1 1 auto; height: 30px; min-width: 0; }
#gx-root .gx-strip { position: absolute; left: 7px; right: 7px; top: 0; bottom: 0; }
#gx-root .gx-day { position: absolute; top: 14px; height: 9px; box-sizing: border-box;
  border-left: 1px solid rgba(6,7,12,.9); background: rgba(150,170,215,.34); }
#gx-root .gx-day.off { background: rgba(150,170,215,.13); }
#gx-root .gx-day span { position: absolute; left: 0; top: -15px; font-size: 10.5px; color: #8f9ab0;
  font-variant-numeric: tabular-nums; white-space: nowrap; }
#gx-root .gx-rng { position: absolute; left: 0; right: 0; top: 8px; width: 100%; height: 20px;
  margin: 0; padding: 0; background: transparent; border: 0; -webkit-appearance: none; appearance: none;
  cursor: pointer; }
#gx-root .gx-rng::-webkit-slider-runnable-track { height: 20px; background: transparent; }
#gx-root .gx-rng::-webkit-slider-thumb { -webkit-appearance: none; width: 14px; height: 20px;
  border-radius: 4px; background: #ffd98a; border: 2px solid #06070c; box-shadow: 0 0 8px rgba(255,217,138,.7); }
#gx-root .gx-rng::-moz-range-track { height: 20px; background: transparent; }
#gx-root .gx-rng::-moz-range-thumb { width: 10px; height: 16px; border-radius: 4px; background: #ffd98a;
  border: 2px solid #06070c; }
#gx-root .gx-sel { flex: 0 0 auto; height: 30px; padding: 0 6px; border-radius: 7px; font-size: 12px;
  border: 1px solid rgba(255,255,255,.2); background: #141824; color: #e9edf5; cursor: pointer; }
#gx-root .gx-tog { flex: 0 0 auto; height: 30px; padding: 0 10px; border-radius: 7px; font-size: 12px;
  border: 1px solid rgba(255,255,255,.2); background: #141824; color: #c5cedd; cursor: pointer; white-space: nowrap; }
#gx-root .gx-tog:hover { border-color: rgba(255,255,255,.4); color: #fff; background: #141824; }
#gx-root .gx-tog[aria-pressed="true"] { border-color: #ffd98a; color: #ffd98a; background: rgba(255,217,138,.12); }
#gx-root .gx-tog:focus-visible { outline: 2px solid #7fb2ff; outline-offset: 2px; }
#gx-root .gx-lg.off { opacity: .35; text-decoration: line-through; }
#gx-root .gx-dot.cc { width: 5px; height: 5px; margin: 0 9px 1px 2px; opacity: .6; box-shadow: 0 0 4px currentColor; }
#gx-root .gx-tip { position: absolute; left: 0; top: 0; max-width: 360px; padding: 5px 9px;
  background: rgba(14,17,26,.92); border: 1px solid rgba(255,255,255,.16); border-radius: 6px;
  color: #eef2f8; font-size: 12px; pointer-events: none; white-space: nowrap; overflow: hidden;
  text-overflow: ellipsis; }
#gx-root .gx-card { position: absolute; right: 20px; bottom: 78px; width: min(320px, calc(100% - 40px));
  box-sizing: border-box; padding: 14px 16px; background: rgba(14,17,26,.92);
  border: 1px solid rgba(255,255,255,.16); border-radius: 10px; -webkit-user-select: text; user-select: text; }
#gx-root .gx-ct { font-size: 15px; font-weight: 700; color: #fff; margin: 0 22px 6px 0; overflow-wrap: anywhere; }
#gx-root .gx-cl { color: #b9c2d4; font-size: 12.5px; }
#gx-root .gx-cl.hot { color: #ff9a86; }
#gx-root .gx-go { display: inline-block; margin-top: 10px; color: #ffd98a; font-weight: 600;
  text-decoration: none; }
#gx-root .gx-go:hover { text-decoration: underline; color: #ffe6ad; }
#gx-root .gx-btn { display: inline-block; height: 28px; margin: 10px 0 0 12px; padding: 0 10px; border-radius: 7px;
  font-size: 12px; border: 1px solid rgba(255,255,255,.22); background: #141824; color: #dfe6f2; cursor: pointer;
  white-space: nowrap; vertical-align: baseline; }
#gx-root .gx-cl + .gx-btn { margin-left: 0; }
#gx-root .gx-btn:hover { border-color: rgba(255,255,255,.45); color: #fff; background: #1b2030; }
#gx-root .gx-btn:disabled { opacity: .5; cursor: default; }
#gx-root .gx-btn:focus-visible { outline: 2px solid #7fb2ff; outline-offset: 2px; }
#gx-root .gx-btn.sm { height: 22px; margin: 0; padding: 0 7px; font-size: 11.5px; }
#gx-root .gx-olist { max-height: 230px; overflow: auto; margin-top: 8px; border-top: 1px solid rgba(255,255,255,.12); }
#gx-root .gx-orow { display: flex; align-items: center; gap: 8px; padding: 6px 0;
  border-bottom: 1px solid rgba(255,255,255,.07); }
#gx-root .gx-orow > div { flex: 1 1 auto; min-width: 0; }
#gx-root .gx-orow a { display: block; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
  color: #e9edf5; text-decoration: none; font-size: 12.5px; }
#gx-root .gx-orow a:hover { text-decoration: underline; }
#gx-root .gx-orow span { color: #8f9ab0; font-size: 11.5px; }
#gx-root .gx-orow.done a { opacity: .45; text-decoration: line-through; }
#gx-root .gx-orow a:focus-visible { outline: 2px solid #7fb2ff; outline-offset: 1px; }
#gx-root .gx-cl.dim { margin-top: 8px; color: #8f9ab0; font-size: 11.5px; }
#gx-root .gx-x { position: absolute; right: 8px; top: 6px; width: 24px; height: 24px; padding: 0;
  border: 0; border-radius: 6px; background: transparent; color: #aab4c8; font-size: 16px; line-height: 1;
  cursor: pointer; }
#gx-root .gx-x:hover { background: rgba(255,255,255,.12); color: #fff; }
#gx-root .gx-err { position: absolute; left: 50%; top: 42%; transform: translate(-50%, -50%);
  max-width: min(520px, calc(100% - 40px)); padding: 16px 20px; background: rgba(14,17,26,.94);
  border: 1px solid rgba(255,140,120,.5); border-radius: 10px; color: #dfe6f2; font-size: 13px; }
#gx-root .gx-err strong { display: block; color: #ffb3a4; font-size: 14px; margin-bottom: 4px; }
#gx-root [hidden] { display: none !important; }
@media (max-width: 640px) {
  #gx-root .gx-date { font-size: 19px; }
  #gx-root .gx-ticker, #gx-root .gx-legend { display: none; }
  #gx-root .gx-bar { left: 10px; right: 10px; gap: 8px; }
  #gx-root .gx-tog { padding: 0 6px; }
}
@media (prefers-reduced-motion: reduce) {
  #gx-root .gx-tk { animation: none; }
}
"""


JS = r"""/* 메일 은하(/stats/galaxy) — WebGL2, 의존 없음.
 *
 * 사람은 별, 메일은 보낸 사람에서 받는 사람으로 나는 빛줄기, 내 답을 기다리는
 * 스레드는 내 둘레를 도는 혜성이다. 자료는 서버가 요청 때마다 DB 에서 만든 JSON
 * (galaxy.build) — 따로 저장하는 것이 없다.
 * CSP(script-src 'self', connect-src 'self') 아래에서 자산으로 돈다 — 인라인
 * 스크립트·외부 라이브러리·eval 이 없다. **메일 제목·이름은 textContent 로만 넣는다**
 * (남이 쓴 글이라 HTML 로 해석되는 자리에 넣으면 그대로 주입 통로다).
 * 화면 확인용 주소 인자: ?t=0..1(그 지점부터) · ?pause=1 · ?fps=1(프레임 계기) · ?mine=1(내 메일만)
 * · ?sel=me|c0(내 별 또는 n번째 혜성의 카드를 열어 둔다).
 */
(function () {
'use strict';
var root = document.getElementById('gx-root');
if (!root) return;

var REDUCED = !!(window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches);
var QS;
try { QS = new URLSearchParams(location.search); } catch (e) { QS = new URLSearchParams(''); }
var TRAIL = 26, CTRAIL = 22, TRSP = .0085, FOV = 50 * Math.PI / 180, FLIGHT = 1.6;

function el(tag, cls, text) {
  var e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
}

// ───────────────────────────────────────────────────────────── 화면 뼈대
var cv = el('canvas', 'gx-cv');
cv.tabIndex = 0;
cv.setAttribute('aria-label', '메일 은하. 사람은 별, 메일은 빛줄기로 그린 지난 메일의 흐름');
var labels = el('div', 'gx-labels');
var hud = el('div', 'gx-hud'), hDate = el('div', 'gx-date'), hSub = el('div', 'gx-sub');
hud.appendChild(hDate); hud.appendChild(hSub);
var ticker = el('div', 'gx-ticker');
if (root.dataset.back) {                       // 상단 메뉴에 칸이 없는 화면이라 돌아갈 길을 화면에 둔다
  var back = el('a', 'gx-back', root.dataset.backLabel || '← 돌아가기');
  back.href = root.dataset.back;
  hud.insertBefore(back, hDate);
}
var fpsBox = el('div', 'gx-fps'); fpsBox.hidden = QS.get('fps') !== '1';
var obsBox = el('div', 'gx-fps'); obsBox.hidden = fpsBox.hidden;     // 자료의 관측값 — 한 번 받을 때마다 갱신
hud.appendChild(fpsBox); hud.appendChild(obsBox);
var legend = el('div', 'gx-legend');
var lgOthers = null;
[['#ff9e5c', '나를 받는 사람으로 보낸 메일'], ['#ff9e5c', '참조로 받은 메일 (작고 흐리게)', 'cc'],
 ['#61d1ff', '내가 보낸 메일'], ['#b8a8ff', '다른 사람끼리 오간 메일', 'oth'],
 ['#ff5a4a', '내 답을 기다리는 스레드']].forEach(function (it) {
  var row = el('div', 'gx-lg'), dot = el('span', 'gx-dot' + (it[2] === 'cc' ? ' cc' : ''));
  dot.style.color = it[0];
  row.appendChild(dot); row.appendChild(el('span', null, it[1]));
  legend.appendChild(row);
  if (it[2] === 'oth') lgOthers = row;
});
var card = el('div', 'gx-card'); card.hidden = true;
var tip = el('div', 'gx-tip'); tip.hidden = true;
var bar = el('div', 'gx-bar');
var btn = el('button', 'gx-play'); btn.type = 'button';
var track = el('div', 'gx-track'), strip = el('div', 'gx-strip');
var rng = el('input', 'gx-rng');
rng.type = 'range'; rng.min = 0; rng.max = 1000; rng.value = 0; rng.id = 'gx-rng';
rng.setAttribute('aria-label', '시간 이동');
track.appendChild(strip); track.appendChild(rng);
var speed = el('select', 'gx-sel'); speed.id = 'gx-speed'; speed.setAttribute('aria-label', '재생 속도');
[['0.5', '느리게'], ['1', '보통'], ['2', '빠르게'], ['4', '아주 빠르게']].forEach(function (o) {
  var op = el('option', null, o[1]); op.value = o[0]; speed.appendChild(op);
});
speed.value = '1';
var spanSel = el('select', 'gx-sel'); spanSel.id = 'gx-span'; spanSel.setAttribute('aria-label', '기간');
[['7', '최근 7일'], ['14', '최근 14일'], ['30', '최근 30일'], ['90', '최근 90일']].forEach(function (o) {
  var op = el('option', null, o[1]); op.value = o[0]; spanSel.appendChild(op);
});
// 내 메일만 — 남들끼리 오간 줄기를 끈다. 참조가 많은 메일함에서 내 흐름만 볼 때.
var mineOnly = QS.get('mine') === '1';
var mineBtn = el('button', 'gx-tog', '내 메일만'); mineBtn.type = 'button';
mineBtn.title = '다른 사람끼리 오간 메일을 끄고 내가 보내고 받은 메일만 봅니다 (M)';
function updMine() {
  mineBtn.setAttribute('aria-pressed', mineOnly ? 'true' : 'false');
  lgOthers.className = 'gx-lg' + (mineOnly ? ' off' : '');
}
bar.appendChild(btn); bar.appendChild(track); bar.appendChild(mineBtn); bar.appendChild(speed); bar.appendChild(spanSel);
updMine();
var err = el('div', 'gx-err'); err.hidden = true;
[cv, labels, hud, ticker, legend, card, tip, bar, err].forEach(function (n) { root.appendChild(n); });

function fail(msg, detail) {
  err.textContent = '';
  err.appendChild(el('strong', null, msg));
  if (detail) err.appendChild(el('div', null, detail));
  err.hidden = false;
}

if (root.dataset.fixed) {                       // Minerva 셸: 상단 nav 아래를 꽉 채운다
  var fit = function () {
    var h = document.querySelector('header.top');
    root.style.top = (h ? h.getBoundingClientRect().bottom : 0) + 'px';
  };
  fit(); window.addEventListener('resize', fit);
}

var gl = cv.getContext('webgl2', {antialias: true, alpha: false, powerPreference: 'low-power'});
if (!gl) {
  fail('이 브라우저에서 WebGL2 를 쓸 수 없습니다.',
       '하드웨어 가속이 꺼져 있거나 그래픽 드라이버가 막혀 있을 수 있습니다. ' +
       '주소창에 chrome://gpu 를 열어 WebGL2 항목을 확인하십시오.');
  return;
}

// ───────────────────────────────────────────────────────────── 셰이더
var PF = ['#version 300 es', 'precision mediump float;',
  'in vec4 v_col; in float v_core; out vec4 o;',
  'void main(){',
  '  vec2 p = gl_PointCoord*2.-1.; float d = dot(p,p);',
  '  if(d>1.) discard;',
  '  float halo = exp(-d*5.)*(1.-d);',
  '  float core = exp(-d*(v_core>1.5 ? 170. : 42.))*min(v_core,1.);',
  '  float ray = v_core>1.5 ? (exp(-abs(p.x)*46.)*exp(-abs(p.y)*3.4) + exp(-abs(p.y)*46.)*exp(-abs(p.x)*3.4))*.55 : 0.;',
  '  halo = v_core>1.5 ? exp(-d*9.)*(1.-d)*.8 + exp(-d*60.)*.9 : halo;',
  '  o = vec4((v_col.rgb*(halo*.7+core+ray) + vec3(core*.7))*v_col.a, 1.);',
  '}'].join('\n');

var BG_V = ['#version 300 es', 'void main(){',
  '  vec2 p = vec2(float((gl_VertexID<<1)&2), float(gl_VertexID&2));',
  '  gl_Position = vec4(p*2.-1., 0., 1.);', '}'].join('\n');
var BG_F = ['#version 300 es', 'precision highp float;',
  'uniform vec2 u_res; uniform vec3 u_cam; out vec4 o;',   // u_cam = yaw, pitch, clock
  'float h(vec2 p){ return fract(sin(dot(p,vec2(127.1,311.7)))*43758.5453); }',
  'float n(vec2 p){ vec2 i=floor(p), f=fract(p); f=f*f*(3.-2.*f);',
  '  return mix(mix(h(i),h(i+vec2(1.,0.)),f.x), mix(h(i+vec2(0.,1.)),h(i+vec2(1.,1.)),f.x), f.y); }',
  'float fbm(vec2 p){ float s=0., a=.5; for(int i=0;i<4;i++){ s+=a*n(p); p=p*2.03+vec2(17.,9.); a*=.5; } return s; }',
  'void main(){',
  '  vec2 uv = (gl_FragCoord.xy-.5*u_res)/u_res.y;',
  '  vec2 q = uv*1.5 + vec2(u_cam.x*.45, u_cam.y*.5);',
  '  float f = fbm(q + fbm(q*1.7 + u_cam.z*.012));',
  '  float g = fbm(q*.8 + 31.);',
  '  vec3 c = vec3(.02,.024,.044) + vec3(.16,.09,.30)*pow(f,2.4) + vec3(.30,.13,.05)*pow(g,3.4);',
  '  c *= 1. - .6*dot(uv,uv);',
  '  o = vec4(max(c,0.), 1.);', '}'].join('\n');

var SKY_V = ['#version 300 es',
  'layout(location=0) in vec3 a_pos; layout(location=1) in vec4 a_par;',   // seed, size, tint, -
  'uniform mat4 u_vp; uniform float u_clock, u_dpr, u_px, u_mode;',
  'out vec4 v_col; out float v_core;',
  'void main(){',
  '  vec3 p = a_pos;',
  '  float tw = .65 + .35*sin(u_clock*(.6+a_par.x*2.2) + a_par.x*40.);',
  '  if(u_mode>.5){',                                                      // 원반 먼지 — 안쪽이 더 빨리 돈다
  '    float r = length(p.xz); float a = u_clock*.035/(.6+r*.25);',
  '    float c = cos(a), s = sin(a);',
  '    p.xz = vec2(c*p.x + s*p.z, -s*p.x + c*p.z);',
  '    vec4 cp = u_vp*vec4(p,1.); gl_Position = cp;',
  '    gl_PointSize = max(1.4*u_dpr, u_px*a_par.y/cp.w);',
  '    v_col = vec4(mix(vec3(.55,.68,1.), vec3(1.,.78,.55), a_par.z), .55*tw);',
  '  } else {',                                                            // 먼 별 — 무한 원점
  '    vec4 cp = u_vp*vec4(p,0.); gl_Position = cp.xyww;',
  '    gl_PointSize = a_par.y*u_dpr*(.8+.4*tw);',
  '    v_col = vec4(mix(vec3(.7,.8,1.), vec3(1.,.9,.8), a_par.z), .8*tw);',
  '  }',
  '  v_core = 0.;', '}'].join('\n');

var NODE_V = ['#version 300 es',
  'layout(location=0) in vec3 a_pos; layout(location=1) in vec4 a_cs; layout(location=2) in float a_glow;',
  'uniform mat4 u_vp; uniform float u_clock, u_dpr, u_px;',
  'out vec4 v_col; out float v_core;',
  'void main(){',
  '  vec4 cp = u_vp*vec4(a_pos,1.); gl_Position = cp;',
  '  float br = 1. + .04*sin(u_clock*1.7 + a_pos.x*3.);',
  '  gl_PointSize = max(3.*u_dpr, u_px*a_cs.w*(1.+.9*a_glow)*br/cp.w);',
  '  v_col = vec4(a_cs.rgb, .85+1.1*a_glow); v_core = 2.;', '}'].join('\n');

var EDGE_V = ['#version 300 es',
  'layout(location=0) in vec3 a_pos; layout(location=1) in vec4 a_col;',
  'uniform mat4 u_vp; out vec4 v_col;',
  'void main(){ gl_Position = u_vp*vec4(a_pos,1.); v_col = a_col; }'].join('\n');
var EDGE_F = ['#version 300 es', 'precision mediump float;', 'in vec4 v_col; out vec4 o;',
  'void main(){ o = vec4(v_col.rgb*v_col.a, 1.); }'].join('\n');

var MAIL_V = ['#version 300 es',
  'layout(location=0) in float a_k;',                                      // 꼬리 번호
  'layout(location=1) in vec3 a_from; layout(location=2) in vec3 a_to;',
  'layout(location=3) in vec4 a_tb;',                                      // 출발 시각, 휨, 종류, 밝기
  'uniform mat4 u_vp; uniform float u_time, u_dur, u_px, u_dpr; uniform vec2 u_gain;',   // 내 줄기, 남의 줄기
  'out vec4 v_col; out float v_core;',
  'void main(){',
  '  vec3 d = a_to - a_from; float L = length(d);',
  '  float mine = a_tb.z<1.5 ? 1. : 0.;',                                  // 나에게 오거나 내가 보낸 줄기
  // 급 g — 1: 받는 사람 줄의 내 메일(나를 지목했거나 내가 지목한 것), .4: 참조 줄의 내 메일,
  // 0: 남들끼리. 머리 크기·흰 심·꼬리 굵기가 급을 따른다(밝기는 a_tb.w 가 따로 낮춘다).
  '  float g = mine>.5 ? (a_tb.w>.99 ? 1. : .4) : 0.;',
  '  float b = a_tb.w*(mine>.5 ? u_gain.x : u_gain.y);',
  '  float p = (u_time - a_tb.x)/u_dur - a_k*' + TRSP + '*min(1., 4.5/L);',
  '  if(b<=0. || p<=0. || p>=1.){ gl_Position = vec4(2.,2.,2.,1.); gl_PointSize = 0.; v_col = vec4(0.); v_core = 0.; return; }',
  '  float e = p*p*(3.-2.*p);',
  '  vec3 side = normalize(cross(d, vec3(0.,1.,0.)) + 1e-4);',
  '  float s = a_tb.y*2.-1.;',
  '  vec3 mid = (a_from+a_to)*.5 + vec3(0.,1.,0.)*L*(.26+.12*abs(s)) + side*L*.22*s;',
  '  vec3 pos = mix(mix(a_from,mid,e), mix(mid,a_to,e), e);',
  '  vec4 cp = u_vp*vec4(pos,1.); gl_Position = cp;',
  '  float tail = 1. - a_k/' + TRAIL + '.;',
  '  float fade = smoothstep(0.,.08,p)*smoothstep(1.,.92,p);',
  '  vec3 col = a_tb.z<.5 ? vec3(1.,.62,.36) : (a_tb.z<1.5 ? vec3(.38,.82,1.) : vec3(.72,.66,1.));',
  // 급이 낮을수록 머리가 작고 흰 심이 옅고 꼬리가 가늘다 — 겹쳐도 윗급을 덮지 못한다.
  '  v_col = vec4(col, (a_k<.5 ? 1. : mix(.45,.72,g)*tail*tail)*fade*b);',
  '  v_core = a_k<.5 ? mix(.3,1.,g) : 0.;',
  '  gl_PointSize = max(1.5*u_dpr, u_px*(a_k<.5 ? mix(.3,.5,g) : mix(.15,.25,g)*tail+.05)*mix(.8,1.,min(1.,a_tb.w))/cp.w);',
  '}'].join('\n');

var COMET_V = ['#version 300 es',
  'layout(location=0) in float a_k;',
  'layout(location=1) in vec4 a_orb;',                                     // 반지름, 기울기, 승교점, 위상
  'layout(location=2) in vec4 a_inf;',                                     // 나타난 시각, 묵은 정도 0~1, 강한 요청, 씨앗
  'uniform mat4 u_vp; uniform float u_time, u_clock, u_px, u_dpr;',
  'out vec4 v_col; out float v_core;',
  'void main(){',
  '  if(u_time < a_inf.x){ gl_Position = vec4(2.,2.,2.,1.); gl_PointSize = 0.; v_col = vec4(0.); v_core = 0.; return; }',
  '  float w = .55/pow(a_orb.x,1.5);',
  '  float ang = a_orb.w + u_clock*w - a_k*.026/a_orb.x;',
  '  vec3 p = vec3(cos(ang)*a_orb.x, 0., sin(ang)*a_orb.x);',
  '  float ci = cos(a_orb.y), si = sin(a_orb.y);',
  '  p = vec3(p.x, -si*p.z, ci*p.z);',
  '  float cn = cos(a_orb.z), sn = sin(a_orb.z);',
  '  p = vec3(cn*p.x + sn*p.z, p.y, -sn*p.x + cn*p.z);',
  '  vec4 cp = u_vp*vec4(p,1.); gl_Position = cp;',
  '  float tail = 1. - a_k/' + CTRAIL + '.;',
  '  float born = smoothstep(0.,.6,u_time - a_inf.x);',
  '  float pulse = 1. + a_inf.y*.45*sin(u_clock*(2.+4.*a_inf.y) + a_inf.w*30.);',
  '  vec3 col = mix(vec3(1.,.86,.35), vec3(1.,.25,.2), a_inf.y);',
  '  v_col = vec4(col, born*(a_k<.5 ? 1. : .5*tail*tail));',
  '  v_core = a_k<.5 ? 1. : 0.;',
  '  gl_PointSize = max(2.*u_dpr, u_px*(a_k<.5 ? .3*pulse*(1.+.4*a_inf.z) : .13*tail)/cp.w);',
  '}'].join('\n');

function sh(type, src) {
  var s = gl.createShader(type);
  gl.shaderSource(s, src); gl.compileShader(s);
  if (!gl.getShaderParameter(s, gl.COMPILE_STATUS))
    throw new Error('셰이더 컴파일 실패: ' + gl.getShaderInfoLog(s));
  return s;
}
function prog(vs, fs) {
  var p = gl.createProgram();
  gl.attachShader(p, sh(gl.VERTEX_SHADER, vs)); gl.attachShader(p, sh(gl.FRAGMENT_SHADER, fs));
  gl.linkProgram(p);
  if (!gl.getProgramParameter(p, gl.LINK_STATUS))
    throw new Error('셰이더 링크 실패: ' + gl.getProgramInfoLog(p));
  var u = {}, n = gl.getProgramParameter(p, gl.ACTIVE_UNIFORMS);
  for (var i = 0; i < n; i++) {
    var info = gl.getActiveUniform(p, i);
    u[info.name] = gl.getUniformLocation(p, info.name);
  }
  return {p: p, u: u};
}
function vbo(data, usage) {
  var b = gl.createBuffer();
  gl.bindBuffer(gl.ARRAY_BUFFER, b); gl.bufferData(gl.ARRAY_BUFFER, data, usage || gl.STATIC_DRAW);
  return b;
}
function attr(loc, size, stride, off, div) {
  gl.enableVertexAttribArray(loc);
  gl.vertexAttribPointer(loc, size, gl.FLOAT, false, stride, off);
  if (div) gl.vertexAttribDivisor(loc, div);
}
function mulberry(a) {
  return function () {
    a |= 0; a = a + 0x6D2B79F5 | 0;
    var t = Math.imul(a ^ a >>> 15, 1 | a);
    t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
    return ((t ^ t >>> 14) >>> 0) / 4294967296;
  };
}

// ───────────────────────────────────────────────────────────── GPU 자원
var G = null;       // 프로그램·고정 버퍼
var S = null;       // 자료에서 만든 장면
var D = null;       // 받은 JSON

function gpuInit() {
  var g = {};
  g.bg = prog(BG_V, BG_F); g.sky = prog(SKY_V, PF); g.node = prog(NODE_V, PF);
  g.edge = prog(EDGE_V, EDGE_F); g.mail = prog(MAIL_V, PF); g.comet = prog(COMET_V, PF);
  g.bgVao = gl.createVertexArray();

  var rnd = mulberry(7), i, a, r;
  var NS = 1500, sky = new Float32Array(NS * 7);
  for (i = 0; i < NS; i++) {
    var z = rnd() * 2 - 1; a = rnd() * 6.2832; r = Math.sqrt(1 - z * z);
    sky.set([r * Math.cos(a), z, r * Math.sin(a), rnd(), .9 + 1.9 * Math.pow(rnd(), 4), rnd(), 0], i * 7);
  }
  g.skyN = NS; g.skyVao = gl.createVertexArray();
  gl.bindVertexArray(g.skyVao); vbo(sky); attr(0, 3, 28, 0); attr(1, 4, 28, 12);

  var ND = 5200, dust = new Float32Array(ND * 7);
  for (i = 0; i < ND; i++) {
    r = 1.6 + 10.5 * Math.pow(rnd(), .8);
    a = (i % 2) * Math.PI + r * .42 + (rnd() + rnd() - 1) * .75;
    dust.set([Math.cos(a) * r, (rnd() + rnd() - 1) * .55 * (1.4 - r / 14), Math.sin(a) * r,
              rnd(), .03 + .05 * rnd(), rnd() * (1 - r / 13), 0], i * 7);
  }
  g.dustN = ND; g.dustVao = gl.createVertexArray();
  gl.bindVertexArray(g.dustVao); vbo(dust); attr(0, 3, 28, 0); attr(1, 4, 28, 12);

  var k = new Float32Array(Math.max(TRAIL, CTRAIL));
  for (i = 0; i < k.length; i++) k[i] = i;
  g.kBuf = vbo(k);
  gl.bindVertexArray(null);
  return g;
}

// ───────────────────────────────────────────────────────────── 시간축
function lower(arr, n, x) {             // arr[i] > x 인 첫 i (0..n)
  var lo = 0, hi = n;
  while (lo < hi) { var mid = (lo + hi) >> 1; if (arr[mid] <= x) lo = mid + 1; else hi = mid; }
  return lo;
}
function parseLocal(iso) {
  var m = /^(\d+)-(\d+)-(\d+)T(\d+):(\d+)/.exec(iso || '');
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) : new Date();
}
var DOW = ['일', '월', '화', '수', '목', '금', '토'];
function pad(n) { return n < 10 ? '0' + n : '' + n; }

// ───────────────────────────────────────────────────────────── 장면 만들기
function build(data) {
  if (S) dispose(S);
  D = data;
  var nodes = data.nodes, n = nodes.length, mails = data.mails, M = mails.length;
  var s = {n: n, M: M}, i, j, m;
  var rnd = mulberry(20260726);

  // 창 안 통계
  var vol = new Float32Array(n);
  s.fromThem = new Int32Array(n); s.toThem = new Int32Array(n); s.waitOf = new Int32Array(n);
  for (i = 0; i < M; i++) {
    m = mails[i];
    var rc = m[2].concat(m[3]);
    vol[m[1]]++;
    for (j = 0; j < rc.length; j++) vol[rc[j]]++;
    if (m[1] !== 0 && rc.indexOf(0) >= 0) s.fromThem[m[1]]++;
    if (m[1] === 0) for (j = 0; j < rc.length; j++) s.toThem[rc[j]]++;
  }
  var nR = n;                                      // 이름 있는 별의 끝 — 테두리 자리(oth)는 그 뒤에 모여 있다
  for (i = 1; i < n; i++) if (nodes[i].oth) { nR = i; break; }
  s.nR = nR;
  // 거리·크기는 서버가 준 교류 강도(w — 인물 화면과 같은 공식). 자동 발송은 양과 무관하게
  // 바깥에 두므로 기준(1위)에서도 뺀다 — 안 빼면 알림 주소 하나가 사람 전부를 바깥으로 민다.
  var sc = new Float32Array(n), wmax = 1e-6;
  for (i = 1; i < nR; i++) { sc[i] = nodes[i].w || 0; if (!nodes[i].bot && sc[i] > wmax) wmax = sc[i]; }

  // 배치 — 나와 많이 오간 사람일수록 가까이, 같은 메일에 자주 함께 나온 사람끼리 이웃
  var pos = new Float32Array(n * 3), R = new Float32Array(n), cs = new Float32Array(n * 4);
  var TINT = [[.76, .86, 1], [1, .94, .84], [1, .84, .72], [.84, .92, 1]];
  for (i = 1; i < n; i++) {
    var nd = nodes[i], w = Math.sqrt(Math.min(1, sc[i] / wmax));
    // R 은 **목표** 거리다 — 별이 많으면 서로 밀려 실제 자리는 이보다 바깥이 된다(순서는 남는다).
    // 테두리 자리(oth)는 배치 계산에서 빼고, 계산이 끝난 뒤 가장 먼 별 바깥에 놓는다.
    if (nd.oth) R[i] = 0;
    else {
      R[i] = nd.bot ? 8.3 + rnd() * 1.1 : 2.8 + 4.6 * (1 - w);
      var a0 = rnd() * 6.2832;
      pos[i * 3] = Math.cos(a0) * R[i]; pos[i * 3 + 2] = Math.sin(a0) * R[i];
    }
    var t = nd.oth ? [.4, .42, .56] : nd.bot ? [.5, .56, .7] : TINT[i % 4];
    cs.set([t[0], t[1], t[2], nd.oth ? .36 : nd.bot ? .5 : .62 + .8 * w], i * 4);
  }
  cs.set([1, .8, .42, 3.0], 0);
  var links = data.links || [], fx = new Float32Array(n), fz = new Float32Array(n);
  // 360회는 세 힘(서로 밀기·이웃끼리 당기기·제 거리로 끌기) + 가운데 맞춤, 마지막 20회는
  // 이웃 선과 가운데 맞춤 없이 밀기와 제 거리로 끌기만 한다(뭉친 곳 풀기).
  // 가운데 맞춤 = 별들의 무게중심을 나에게. 방향 자체에는 뜻이 없으므로(뜻은 '누구와
  // 이웃인가'뿐) 잃는 것이 없다 — 안 맞추면 이웃끼리 당기는 힘 때문에 한쪽으로 쏠린다.
  // 거리에는 뜻이 있으므로(교류 강도) **방향으로만** 민다: 나를 향한 성분은 뺀다. 안 빼면
  // 별이 하나뿐일 때 제 자리가 곧 무게중심이라 안쪽으로 끌려 들어온다.
  for (var it = 0; it < 380; it++) {
    var fin = it >= 360, alpha = fin ? .5 * (1 - (it - 360) / 20) : 1 - it / 360, dx, dz, d2, d, f;
    fx.fill(0); fz.fill(0);
    for (i = 1; i < nR; i++) for (j = i + 1; j < nR; j++) {
      dx = pos[i * 3] - pos[j * 3]; dz = pos[i * 3 + 2] - pos[j * 3 + 2];
      d2 = Math.max(.05, dx * dx + dz * dz); f = 1.3 / d2; d = Math.sqrt(d2);
      fx[i] += dx / d * f; fz[i] += dz / d * f; fx[j] -= dx / d * f; fz[j] -= dz / d * f;
    }
    for (var li = 0; li < links.length && !fin; li++) {
      i = links[li][0]; j = links[li][1];
      dx = pos[j * 3] - pos[i * 3]; dz = pos[j * 3 + 2] - pos[i * 3 + 2];
      d = Math.sqrt(dx * dx + dz * dz) || 1e-3; f = .018 * Math.min(8, links[li][2]) * (d - 1.3);
      fx[i] += dx / d * f; fz[i] += dz / d * f; fx[j] -= dx / d * f; fz[j] -= dz / d * f;
    }
    var cx = 0, cz = 0;
    for (i = 1; i < nR && !fin; i++) { cx += pos[i * 3]; cz += pos[i * 3 + 2]; }
    // 별이 몇 개뿐이면 맞추지 않는다 — 둘셋을 사방으로 벌리면 이웃이라는 뜻이 사라진다(6개까지 0, 16개부터 온전히).
    var ck = .5 * Math.min(1, Math.max(0, (nR - 7) / 10)) / Math.max(1, nR - 1);
    cx *= ck; cz *= ck;
    for (i = 1; i < nR; i++) {
      d = Math.sqrt(pos[i * 3] * pos[i * 3] + pos[i * 3 + 2] * pos[i * 3 + 2]) || 1e-3;
      f = (cx * pos[i * 3] + cz * pos[i * 3 + 2]) / d;               // 무게중심 힘 중 나를 향한 성분
      fx[i] -= cx - f * pos[i * 3] / d; fz[i] -= cz - f * pos[i * 3 + 2] / d;
      f = (R[i] - d) * .3;
      fx[i] += pos[i * 3] / d * f; fz[i] += pos[i * 3 + 2] / d * f;
      var st = Math.sqrt(fx[i] * fx[i] + fz[i] * fz[i]), cap = Math.min(1, .45 / (st || 1));
      pos[i * 3] += fx[i] * cap * alpha; pos[i * 3 + 2] += fz[i] * cap * alpha;
    }
  }
  var far = 0;
  for (i = 1; i < nR; i++) far = Math.max(far, Math.hypot(pos[i * 3], pos[i * 3 + 2]));
  for (i = nR; i < n; i++) {                       // 테두리 — 서버가 준 번호(k)대로, 모든 별의 바깥 고리에
    R[i] = Math.max(10.3, far + .8) + (nodes[i].k % 2) * .55;
    var ar = (nodes[i].k + .5) / (data.rim || 64) * 6.2832;
    pos[i * 3] = Math.cos(ar) * R[i]; pos[i * 3 + 2] = Math.sin(ar) * R[i];
  }
  for (i = 1; i < n; i++) pos[i * 3 + 1] = (rnd() - .5) * 1.5 * (R[i] / 9);
  s.pos = pos; s.cs = cs; s.vol = vol;
  // 쏠림 — 방향 단위벡터 평균의 길이(0 = 사방 고름, 1 = 전부 한쪽). ?fps=1 에 찍는다.
  // 전체만 보면 이름표가 붙는 가까운 몇 명이 한쪽에 뭉친 것을 못 잡는다 — 둘 다 잰다.
  function lean(pick) {
    var lx = 0, lz = 0, ln = 0, q, dd;
    for (q = 1; q < nR; q++) {
      if (!pick(q)) continue;
      dd = Math.hypot(pos[q * 3], pos[q * 3 + 2]) || 1;
      lx += pos[q * 3] / dd; lz += pos[q * 3 + 2] / dd; ln++;
    }
    return ln ? Math.hypot(lx, lz) / ln : 0;
  }
  s.lean = lean(function (q) { return !nodes[q].bot; });
  var maxR = 6;
  for (i = 1; i < n; i++) maxR = Math.max(maxR, Math.hypot(pos[i * 3], pos[i * 3 + 2]));
  dist = Math.max(9, Math.min(20, maxR * 1.4));

  // 시간축 — 한가한 밤·주말은 빨리, 몰리는 시간은 천천히(실제 시각 45% + 순번 55%)
  var spanMin = M ? Math.max(1, mails[M - 1][0]) : 1;
  // 재생 길이 40초~2분. 그보다 많은 메일은 초당 통수가 늘 뿐이라, 겹쳐도 하얗게
  // 타지 않게 빛줄기를 어둡게 하고(gain) 한 통이 내는 줄기 수를 줄인다(cap).
  s.DUR = Math.max(40, Math.min(120, M * .22));
  s.gain = Math.max(.45, Math.min(1, 14 / (M / s.DUR || 1)));
  // 별·선이 한 통에 반짝이는 세기. 초당 5통까지는 그대로, 그 위로는 반비례 — 안 줄이면
  // 큰 메일함에서 가운데가 하얗게 타고 모든 이름표가 켜진 채로 남는다(1만 6천 통 실측).
  s.kick = Math.min(1, 5 / (M / s.DUR || 1));
  // 한 통이 내는 줄기 수의 상한. capTo·capCc 는 내가 보낸 메일, capOth 는 남이 보낸
  // 메일에서 **나 말고 다른 사람에게** 가는 줄기 — 나에게 오는 줄기는 상한 밖이다.
  var capTo = M > 3000 ? 4 : 8, capCc = M > 3000 ? 2 : 6, capOth = M > 3000 ? 2 : 4;
  s.wT = new Float32Array(M); s.mm = new Float32Array(M);
  for (i = 0; i < M; i++) {
    s.mm[i] = mails[i][0];
    s.wT[i] = s.DUR * .97 * (.45 * mails[i][0] / spanMin + .55 * i / Math.max(1, M - 1));
  }
  s.warp = function (min) {
    if (!M || min <= s.mm[0]) return 0;
    if (min >= s.mm[M - 1]) return s.wT[M - 1];
    var k = lower(s.mm, M, min) - 1, g = (min - s.mm[k]) / Math.max(1e-6, s.mm[k + 1] - s.mm[k]);
    return s.wT[k] + g * (s.wT[k + 1] - s.wT[k]);
  };
  s.unwarp = function (T) {
    if (!M || T <= s.wT[0]) return M ? s.mm[0] : 0;
    if (T >= s.wT[M - 1]) return s.mm[M - 1];
    var k = lower(s.wT, M, T) - 1, g = (T - s.wT[k]) / Math.max(1e-6, s.wT[k + 1] - s.wT[k]);
    return s.mm[k] + g * (s.mm[k + 1] - s.mm[k]);
  };
  s.base = parseLocal(data.t0);
  s.recvAt = new Int32Array(M + 1); s.sentAt = new Int32Array(M + 1);
  for (i = 0; i < M; i++) {
    m = mails[i];
    s.recvAt[i + 1] = s.recvAt[i] + (m[1] !== 0 && (m[2].indexOf(0) >= 0 || m[3].indexOf(0) >= 0) ? 1 : 0);
    s.sentAt[i + 1] = s.sentAt[i] + (m[1] === 0 ? 1 : 0);
  }

  // 선 — 나와 각 사람, 그리고 함께 자주 나온 사람끼리
  var edges = [], emap = {};
  function addEdge(a, b, wt) {
    var key = a < b ? a * 4096 + b : b * 4096 + a;
    if (emap[key] != null) return;
    emap[key] = edges.length; edges.push([a, b, wt]);
  }
  for (i = 1; i < nR; i++) if (vol[i] > 0) addEdge(0, i, .012 + .04 * Math.sqrt(Math.min(1, sc[i] / wmax)));
  for (i = 0; i < links.length; i++) addEdge(links[i][0], links[i][1], .008 + .006 * Math.min(6, links[i][2]));
  var E = edges.length, epos = new Float32Array(E * 6);
  for (i = 0; i < E; i++) {
    epos.set(pos.subarray(edges[i][0] * 3, edges[i][0] * 3 + 3), i * 6);
    epos.set(pos.subarray(edges[i][1] * 3, edges[i][1] * 3 + 3), i * 6 + 3);
  }
  s.edges = edges; s.emap = emap; s.E = E;
  s.heat = new Float32Array(E); s.ecol = new Float32Array(E * 8);

  // 메일 — 받는 사람마다 빛줄기 하나(인스턴스), 꼬리는 셰이더가 그린다.
  // 이 그림의 주인공은 **내 메일**이다. 나에게 오는 줄기는 한 통에 꼭 하나, 맨 먼저
  // 떠나고 상한에 잘리지 않는다(예전에는 참조 줄 뒤쪽에 있으면 잘려서 안 그려졌다).
  // 남들끼리의 줄기는 한 통에 capOth 개까지이고, 줄기가 많은 통일수록 하나하나를
  // 어둡게 한다 — 참조 12명짜리 한 통이 내 줄기 하나를 12배로 덮지 않게.
  // 받는 사람 줄과 참조 줄은 급이 다르다 — 나를 지목한 메일(내가 처리할 것)과 참조로 흘러온
  // 메일이 같은 세기로 날면 참조가 많은 메일함에서 지목한 메일이 묻힌다. CC = 참조의 밝기.
  var rowsI = [], nDirect = 0, CC = .45;
  s.nMine = 0; s.nOth = 0;
  function put(from, to, tt, kind, b) {
    rowsI.push([pos[from * 3], pos[from * 3 + 1], pos[from * 3 + 2], pos[to * 3], pos[to * 3 + 1], pos[to * 3 + 2],
                tt, rnd(), kind, b]);
    if (kind === 2) s.nOth++; else s.nMine++;
  }
  for (i = 0; i < M; i++) {
    m = mails[i];
    var from = m[1], c = 0, pass, list;
    if (from === 0) {                              // 내가 보낸 메일 — 받는 사람마다
      nDirect++;
      for (pass = 0; pass < 2; pass++) {
        list = m[2 + pass];
        for (j = 0; j < list.length && j < (pass ? capCc : capTo); j++) {
          if (list[j] !== 0) put(0, list[j], s.wT[i] + (c++) * .035, 1, pass ? CC : 1);
        }
      }
      continue;
    }
    var meTo = m[2].indexOf(0) >= 0, meCc = !meTo && m[3].indexOf(0) >= 0;
    if (meTo) nDirect++;
    if (meTo || meCc) put(from, 0, s.wT[i] + (c++) * .035, 0, meTo ? 1 : CC);
    var oth = [];
    for (pass = 0; pass < 2; pass++) {
      list = m[2 + pass];
      for (j = 0; j < list.length && oth.length < capOth; j++) {
        if (list[j] !== 0 && list[j] !== from && list[j] < nR) oth.push([list[j], pass]);   // 테두리로 가는 남의 줄기는 안 그린다
      }
    }
    var share = 1 / Math.sqrt(Math.max(1, oth.length * .5));
    for (j = 0; j < oth.length; j++) put(from, oth[j][0], s.wT[i] + (c++) * .035, 2, (oth[j][1] ? .3 : .62) * share);
  }
  // 출발 시각순 — draw() 가 '지금 날고 있는 구간'을 이분 탐색으로 고른다.
  rowsI.sort(function (a, b) { return a[6] - b[6]; });
  var inst = new Float32Array(rowsI.length * 10);
  s.instN = rowsI.length; s.instT0 = new Float32Array(s.instN);
  for (i = 0; i < s.instN; i++) { inst.set(rowsI[i], i * 10); s.instT0[i] = rowsI[i][6]; }
  // 내 줄기는 남의 줄기만큼 어둡게 하지 않는다 — 몰리는 메일함에서도 제 밝기로 보여야 한다.
  s.gainMe = Math.max(.7, Math.min(1, 14 / (nDirect / s.DUR || 1)));

  // 혜성 — 내 답을 기다리는 스레드. 오래 묵을수록 붉고, 나에게 가깝다
  var waits = data.wait || [], cm = new Float32Array(waits.length * 8);
  s.comets = [];
  for (i = 0; i < waits.length; i++) {
    var wd = waits[i], age = Math.min(1, wd.d / 10);
    var o = {r: 2.35 - 1.3 * age + (rnd() - .5) * .25, incl: (rnd() - .5) * 1.0, node: rnd() * 6.2832,
             ph: rnd() * 6.2832, born: wd.m <= 0 ? -1 : s.warp(wd.m), age: age, d: wd};
    s.comets.push(o);
    cm.set([o.r, o.incl, o.node, o.ph, o.born, age, wd.hot ? 1 : 0, rnd()], i * 8);
    if (wd.p > 0 && wd.p < n) s.waitOf[wd.p]++;
  }
  s.bornSorted = new Float32Array(s.comets.map(function (c) { return c.born; }).sort(function (a, b) { return a - b; }));

  // 버퍼
  s.bufs = [];
  function B(dat, usage) { var b = vbo(dat, usage); s.bufs.push(b); return b; }
  s.glow = new Float32Array(n);
  s.nodeVao = gl.createVertexArray(); gl.bindVertexArray(s.nodeVao);
  B(pos); attr(0, 3, 12, 0); B(cs); attr(1, 4, 16, 0);
  s.glowBuf = B(s.glow, gl.DYNAMIC_DRAW); attr(2, 1, 4, 0);
  s.edgeVao = gl.createVertexArray(); gl.bindVertexArray(s.edgeVao);
  B(epos); attr(0, 3, 12, 0);
  s.ecolBuf = B(s.ecol, gl.DYNAMIC_DRAW); attr(1, 4, 16, 0);
  s.mailVao = gl.createVertexArray(); gl.bindVertexArray(s.mailVao);
  gl.bindBuffer(gl.ARRAY_BUFFER, G.kBuf); attr(0, 1, 4, 0);
  s.instBuf = B(inst); attr(1, 3, 40, 0, 1); attr(2, 3, 40, 12, 1); attr(3, 4, 40, 24, 1);
  s.cometVao = gl.createVertexArray(); gl.bindVertexArray(s.cometVao);
  gl.bindBuffer(gl.ARRAY_BUFFER, G.kBuf); attr(0, 1, 4, 0);
  B(cm); attr(1, 4, 32, 0, 1); attr(2, 4, 32, 16, 1);
  gl.bindVertexArray(null);
  s.vaos = [s.nodeVao, s.edgeVao, s.mailVao, s.cometVao];

  // 이름표 — 많이 오간 사람은 늘 보이고, 나머지는 메일이 오갈 때 떠오른다
  labels.textContent = '';
  var order = [], shown = 0;
  for (i = 1; i < nR; i++) if (!nodes[i].bot) order.push(i);       // 자동 발송·테두리 자리는 이름표가 늘 뜨지 않는다
  order.sort(function (a, b) { return sc[b] - sc[a]; });
  s.always = new Uint8Array(n); s.always[0] = 1;
  for (i = 0; i < order.length && shown < 9; i++, shown++) s.always[order[i]] = 1;
  s.leanTop = lean(function (q) { return s.always[q] === 1; });
  s.lb = []; s.lbOp = new Float32Array(n).fill(-1);
  for (i = 0; i < n; i++) {
    var lb = el('div', 'gx-lb' + (i === 0 ? ' me' : nodes[i].bot || nodes[i].oth ? ' bot' : ''), nodes[i].n);
    lb.style.opacity = '0';
    labels.appendChild(lb); s.lb.push(lb);
  }

  // 날짜 띠 — 날마다 한 칸. 폭이 넓은 날이 메일이 몰린 날이다
  strip.textContent = '';
  var day0 = new Date(s.base.getFullYear(), s.base.getMonth(), s.base.getDate());
  var offMin = (s.base - day0) / 60000, nd2 = Math.ceil((spanMin + offMin) / 1440) || 1, left = 0;
  s.dayT = [0];
  for (i = 0; i < nd2; i++) {
    var endT = i === nd2 - 1 ? s.DUR : s.warp((i + 1) * 1440 - offMin);
    var day = new Date(day0.getTime() + i * 86400000), dw = day.getDay();
    var seg = el('div', 'gx-day' + (dw === 0 || dw === 6 ? ' off' : ''));
    seg.style.left = (left / s.DUR * 100) + '%';
    seg.style.width = (Math.max(0, endT - left) / s.DUR * 100) + '%';
    if (dw === 1 || i === 0) seg.appendChild(el('span', null, (day.getMonth() + 1) + '/' + day.getDate()));
    strip.appendChild(seg);
    left = endT; s.dayT.push(endT);
  }

  s.shown = shown;
  S = s;
  obsText();
  T = 0; pSend = 0; pLand = 0; ended = false; sel = null; hover = null;
  card.hidden = true; oldOpen = false; ticker.textContent = '';
  tgt[0] = tgt[1] = tgt[2] = 0;
  if (spanSel.value !== String(data.days)) spanSel.value = String(data.days);
  s.tail = data.cut ? ' · 메일이 많아 최근 ' + data.cut.toLocaleString() + '통만 그렸습니다' : '';
  if (!M) fail('이 기간에는 메일이 없습니다.', '기간을 넓혀 보십시오.'); else err.hidden = true;
  var qt = parseFloat(QS.get('t'));
  if (!isNaN(qt)) seek(qt * s.DUR);
  playing = !(REDUCED || QS.get('pause') === '1');
  if (REDUCED) seek(s.DUR);
  updBtn();
  if (!hooked) {                                   // 화면 확인용 — 처음 한 번만 카드를 연다
    hooked = true;
    var qs = QS.get('sel') || '';
    if (qs === 'me') select({k: 'n', i: 0});
    else if (/^c[0-9]+$/.test(qs) && s.comets[+qs.slice(1)]) select({k: 'c', i: +qs.slice(1)});
  }
}
var hooked = false;

function dispose(s) {
  s.bufs.forEach(function (b) { gl.deleteBuffer(b); });
  s.vaos.forEach(function (v) { gl.deleteVertexArray(v); });
}

// ───────────────────────────────────────────────────────────── 카메라·행렬
var W = 1, H = 1, dpr = 1;
var yaw = .6, pitch = .52, dist = 15.5, tgt = [0, 0, 0], tgtGoal = [0, 0, 0];
var VP = new Float32Array(16), lastTouch = -10;

function camera() {
  var cp = Math.cos(pitch), ex = tgt[0] + dist * cp * Math.sin(yaw), ey = tgt[1] + dist * Math.sin(pitch),
      ez = tgt[2] + dist * cp * Math.cos(yaw);
  var zx = ex - tgt[0], zy = ey - tgt[1], zz = ez - tgt[2], zl = Math.hypot(zx, zy, zz);
  zx /= zl; zy /= zl; zz /= zl;
  var xx = zz, xy = 0, xz = -zx, xl = Math.hypot(xx, xz) || 1;          // up(0,1,0) × z
  xx /= xl; xz /= xl;
  var yx = zy * xz - zz * xy, yy = zz * xx - zx * xz, yz = zx * xy - zy * xx;
  var t = 1 / Math.tan(FOV / 2), asp = W / H, nr = .1, fr = 200;
  var a = t / asp, b = t, c = (fr + nr) / (nr - fr), dd = 2 * fr * nr / (nr - fr);
  var tx = -(xx * ex + xy * ey + xz * ez), ty = -(yx * ex + yy * ey + yz * ez), tz = -(zx * ex + zy * ey + zz * ez);
  // VP = P · V (열 우선)
  VP[0] = a * xx; VP[1] = b * yx; VP[2] = c * zx; VP[3] = -zx;
  VP[4] = a * xy; VP[5] = b * yy; VP[6] = c * zy; VP[7] = -zy;
  VP[8] = a * xz; VP[9] = b * yz; VP[10] = c * zz; VP[11] = -zz;
  VP[12] = a * tx; VP[13] = b * ty; VP[14] = c * tz + dd; VP[15] = -tz;
}
var pj = [0, 0, 0];
function proj(x, y, z) {
  var cw = VP[3] * x + VP[7] * y + VP[11] * z + VP[15];
  if (cw <= .05) return false;
  pj[0] = ((VP[0] * x + VP[4] * y + VP[8] * z + VP[12]) / cw * .5 + .5) * W;
  pj[1] = (1 - ((VP[1] * x + VP[5] * y + VP[9] * z + VP[13]) / cw * .5 + .5)) * H;
  pj[2] = cw;
  return true;
}
function cometPos(c, clock, out) {
  var ang = c.ph + clock * .55 / Math.pow(c.r, 1.5);
  var x = Math.cos(ang) * c.r, z = Math.sin(ang) * c.r;
  var ci = Math.cos(c.incl), si = Math.sin(c.incl), y = -si * z; z = ci * z;
  var cn = Math.cos(c.node), sn = Math.sin(c.node);
  out[0] = cn * x + sn * z; out[1] = y; out[2] = -sn * x + cn * z;
}
function resize() {
  var r = root.getBoundingClientRect();
  dpr = Math.min(2, window.devicePixelRatio || 1);
  W = Math.max(1, r.width); H = Math.max(1, r.height);
  var w = Math.round(W * dpr), h = Math.round(H * dpr);
  if (cv.width !== w || cv.height !== h) { cv.width = w; cv.height = h; }
}

// ───────────────────────────────────────────────────────────── 재생 상태
var T = 0, clock = 0, playing = true, ended = false, rate = 1, pSend = 0, pLand = 0;
var hover = null, sel = null, ptr = null, lastTick = -9, lastHud = '', lastDate = '';

function seek(t) {
  if (!S) return;
  T = Math.max(0, Math.min(S.DUR, t));
  pSend = lower(S.wT, S.M, T); pLand = lower(S.wT, S.M, T - FLIGHT);
  ended = T >= S.DUR;
  ticker.textContent = '';
}
function updBtn() {
  btn.textContent = ended ? '↺' : playing ? '❚❚' : '▶';
  btn.title = ended ? '처음부터 다시' : playing ? '멈춤' : '재생';
  btn.setAttribute('aria-label', btn.title);
}
function name(i) { return i === 0 ? '나' : D.nodes[i].n; }
function tick(m) {
  var who = el('b', null), line = el('div', 'gx-tk' + (m[1] === 0 ? ' out' : ''));
  // 상대가 테두리 자리면 자리 이름('그 밖 N명') 대신 서버가 실어 준 그 사람 이름(m[5])
  if (m[1] === 0) who.textContent = '나 → ' + (m[2].length ? (m[2][0] >= S.nR && m[5] ? m[5] : name(m[2][0])) + (m[2].length > 1 ? ' 외 ' + (m[2].length - 1) : '') : '');
  else who.textContent = (m[1] >= S.nR && m[5] ? m[5] : name(m[1])) + ' → 나';
  line.appendChild(who); line.appendChild(el('span', null, m[4] || '(제목 없음)'));
  ticker.insertBefore(line, ticker.firstChild);
  while (ticker.childNodes.length > 5) ticker.removeChild(ticker.lastChild);
}
/* 별과 선이 반짝이는 몫도 줄기와 같은 급으로 나눈다. 나를 거치지 않는 쪽(남이 남에게
   보낸 줄기의 끝 별, 남들 사이의 선)은 OTH 만큼만 — '내 메일만'이면 0 이다. */
var OTH = .3;
function fire(i) {
  var m = D.mails[i], s = m[1], j, e;
  var k = S.kick, ko = mineOnly ? 0 : OTH;
  S.glow[s] = Math.min(2, S.glow[s] + .7 * k * (s === 0 || m[2].indexOf(0) >= 0 ? 1 : .5));
  for (var pass = 0; pass < 2; pass++) for (j = 0; j < m[2 + pass].length; j++) {
    var r = m[2 + pass][j];
    e = S.emap[s < r ? s * 4096 + r : r * 4096 + s];
    if (e != null) S.heat[e] = Math.min(1.5, S.heat[e] + (pass ? .3 : .8) * k * (s === 0 || r === 0 ? 1 : ko));
  }
  if ((s === 0 || m[2].indexOf(0) >= 0) && clock - lastTick > .45) { lastTick = clock; tick(m); }
}
function land(i) {
  var m = D.mails[i], j, r, k = S.kick, ko = m[1] === 0 ? 1 : mineOnly ? 0 : OTH;
  for (j = 0; j < m[2].length; j++) { r = m[2][j]; S.glow[r] = Math.min(2, S.glow[r] + .55 * k * (r === 0 ? 1 : ko)); }
  for (j = 0; j < m[3].length; j++) { r = m[3][j]; S.glow[r] = Math.min(2, S.glow[r] + .2 * k * (r === 0 ? 1 : ko)); }
}

// ───────────────────────────────────────────────────────────── 고르기
var c3 = [0, 0, 0];
function pick(x, y) {
  if (!S) return null;
  var best = null, bd = 1e9, i, d, rad;
  for (i = 0; i < S.n; i++) {
    if (!proj(S.pos[i * 3], S.pos[i * 3 + 1], S.pos[i * 3 + 2])) continue;
    rad = Math.max(13, S.cs[i * 4 + 3] * (H / (2 * Math.tan(FOV / 2))) / pj[2] * .2);
    d = Math.hypot(pj[0] - x, pj[1] - y);
    if (d < rad && d < bd) { bd = d; best = {k: 'n', i: i}; }
  }
  for (i = 0; i < S.comets.length; i++) {
    if (S.comets[i].born > T) continue;
    cometPos(S.comets[i], clock, c3);
    if (!proj(c3[0], c3[1], c3[2])) continue;
    d = Math.hypot(pj[0] - x, pj[1] - y);
    if (d < 14 && d < bd + 6) { bd = d - 6; best = {k: 'c', i: i}; }
  }
  return best;
}
function describe(h) {
  if (h.k === 'n') {
    if (h.i === 0) return name(0) === '나' ? D.nodes[0].n + ' (나)' : D.nodes[0].n;
    var nd = D.nodes[h.i];
    return nd.n + ' · 받은 메일 ' + S.fromThem[h.i] + ' · 보낸 메일 ' + S.toThem[h.i];
  }
  var w = S.comets[h.i].d;
  return (w.s || '(제목 없음)') + ' · ' + (w.p > 0 ? name(w.p) + ' · ' : '') + w.d + '일째';
}
/* 처리함 — 그 요청에 "더 답할 필요 없음" 표시를 남긴다(CLI `waiting --done` 과 같은 기록).
   답장을 보내면 요청은 저절로 닫히지만, 회의·구두로 끝낸 것은 닫을 길이 없어 계속 돈다.
   메일은 그대로이고, 같은 스레드에 새 요청이 오면 다시 뜬다. 되돌릴 수 있다.
   서버의 답은 낱말 하나다 — done · none · changed · undone. **그 낱말일 때만** 성공으로
   본다(상태 코드만 보면, 실패가 다른 화면으로 넘겨져 200 이 온 것도 성공이 된다). */
var oldOpen = false, dataGen = 0;
var WORDS = {done: 1, none: 1, changed: 1, undone: 1};
function handle(verb, w) {
  return fetch('/stats/galaxy/' + verb, {method: 'POST', credentials: 'same-origin',
    headers: {'X-Requested-With': 'fetch', 'Content-Type': 'application/x-www-form-urlencoded'},
    body: 'tid=' + encodeURIComponent(w.tid) + '&src=' + encodeURIComponent(w.src || '')}).then(function (r) {
    if (r.status === 503) throw new Error('다른 작업이 저장하는 중입니다 — 잠시 뒤 다시 눌러 주십시오');
    if (!r.ok) throw new Error('서버 응답 ' + r.status);
    return r.text();
  }).then(function (word) {
    if (!WORDS[word]) throw new Error('서버가 알 수 없는 답을 보냈습니다');
    if (word === 'done' || word === 'undone') dataGen++;        // 그 전에 떠난 자료 요청은 낡았다
    return word;
  });
}
function reloadKeep() {                   // 자료를 다시 받아 같은 자리·같은 시각으로 돌아온다
  var k = {yaw: yaw, pitch: pitch, dist: dist, T: T, playing: playing, ended: ended}, g = dataGen;
  return getJson(D.days).then(function (data) {
    // 받는 사이 또 무언가를 내렸으면 이 자료는 낡았다. 버리기만 하면 아무도 다시 그리지
    // 않아 내린 혜성이 남는다(독립 검토에서 나옴) — 다시 받는다.
    if (g !== dataGen) return reloadKeep();
    build(data); yaw = k.yaw; pitch = k.pitch; dist = k.dist;
    seek(k.ended ? S.DUR : Math.min(k.T, S.DUR)); playing = k.playing && !k.ended; updBtn();
  });
}
function title(w) { return w.s || '(제목 없음)'; }
function cardOpen(text) {
  card.textContent = '';
  var close = el('button', 'gx-x', '×'); close.type = 'button'; close.setAttribute('aria-label', '닫기');
  close.addEventListener('click', function () { select(null); cv.focus(); });
  card.appendChild(close);
  card.appendChild(el('div', 'gx-ct', text));
  card.hidden = false;
}
function redraw(then) {                   // 내린 뒤 다시 그리기 — 실패해도 '내렸다'는 사실은 말한다
  return reloadKeep().then(then, function () {
    then();
    note('화면을 다시 그리지 못했습니다 — 새로 고치면 반영됩니다');
  });
}
function cometDone(w) {                   // 혜성 카드의 [처리함]
  var b = el('button', 'gx-btn', '처리함'); b.type = 'button';
  b.title = '답할 필요가 없는 요청입니다 — 메일은 그대로 두고 여기서만 내립니다. 새 요청이 오면 다시 뜹니다.';
  b.addEventListener('click', function () {
    b.disabled = true;
    handle('done', w).then(function (word) {
      if (word === 'done') return redraw(function () { handled(w); });
      return redraw(function () {
        select(null); cv.focus();
        note(word === 'changed' ? '그 사이 이 스레드에 새 요청이 왔습니다 — 내리지 않았습니다: ' + title(w)
                                : '이미 닫힌 요청입니다: ' + title(w));
      });
    }).catch(function (e) { b.disabled = false; note('처리하지 못했습니다: ' + String(e && e.message || e)); });
  });
  return b;
}
function handled(w) {                     // 방금 내린 것 — 되돌릴 길을 바로 준다
  var undo = el('button', 'gx-btn', '되돌리기'); undo.type = 'button';
  undo.addEventListener('click', function () {
    undo.disabled = true;
    handle('undo', w).then(function (word) {
      return redraw(function () {
        select(null); cv.focus();
        note(word === 'undone' ? '되돌렸습니다: ' + title(w) : '되돌릴 것이 없습니다: ' + title(w));
      });
    }).catch(function (e) { undo.disabled = false; note('되돌리지 못했습니다: ' + String(e && e.message || e)); });
  });
  sel = null; tgtGoal = [0, 0, 0];
  cardOpen(title(w));
  card.appendChild(el('div', 'gx-cl', '처리함으로 내렸습니다. 메일은 그대로이고, 새 요청이 오면 다시 뜹니다.'));
  card.appendChild(undo);
  undo.focus();                           // 카드를 새로 지었으니 자판 초점을 화면 안에 둔다
}
/* 묵어서 안 그린 요청 — 하나씩 열어 보고 내린다. 이쪽은 그림에 없는 것들이라 다시 그릴
   필요가 없다: 줄을 그 자리에서 바꾸고(초점·스크롤이 그대로다) 같은 단추가 [되돌리기]가 된다. */
function oldHeadText() { return D.wait_days + '일 넘게 묵은 요청 ' + D.wait_old + '개는 그리지 않았습니다.'; }
function oldRow(w, head, data) {
  var row = el('div', 'gx-orow'), left = el('div', null), b = el('button', 'gx-btn sm', ''); b.type = 'button';
  var a = el('a', null, title(w)); a.href = '/thread/' + w.tid;
  left.appendChild(a); left.appendChild(el('span', null, (w.who ? w.who + ' · ' : '') + w.d + '일째'));
  row.appendChild(left); row.appendChild(b);
  function paint() {
    row.className = 'gx-orow' + (w.done ? ' done' : '');
    b.textContent = w.done ? '되돌리기' : '처리함'; b.disabled = false;
  }
  function mark(done) {                   // 화면이 들고 있는 자료를 서버와 같게 — 머리글 숫자가 이것을 읽는다
    w.done = done; D.wait_old += done ? -1 : 1;
    if (D.obs) D.obs.handled = (D.obs.handled || 0) + (done ? 1 : -1);
    head.textContent = oldHeadText(); obsText();
  }
  b.addEventListener('click', function () {
    var undoing = !!w.done;
    b.disabled = true;
    handle(undoing ? 'undo' : 'done', w).then(function (word) {
      // 답을 기다리는 사이 자료를 새로 받았으면(D !== data) 이 줄은 옛 목록의 것이다 —
      // 새 자료의 숫자를 건드리지 않고 다시 받아 맞춘다.
      if (D === data && word === 'done' && !undoing) mark(true);
      else if (D === data && word === 'undone' && undoing) mark(false);
      else if (D !== data && (word === 'done' || word === 'undone')) {
        return redraw(function () { oldOpen = true; select({k: 'n', i: 0}); });
      } else {
        // 서버의 상태가 이 줄과 다르다(다른 곳에서 되돌렸거나, 닫혔거나, 새 요청이 왔다).
        // 줄을 짐작으로 고쳐 쓰지 않는다 — 목록을 다시 받아 맞춘다.
        return redraw(function () {
          oldOpen = true; select({k: 'n', i: 0});
          var first = card.querySelector('.gx-olist a'); if (first) first.focus();
          // 알림은 다시 그린 **뒤에** 쓴다 — 다시 그릴 때 한 줄 소식이 비워진다
          note(word === 'changed' ? '그 사이 이 스레드에 새 요청이 왔습니다 — 내리지 않았습니다: ' + title(w)
               : undoing ? '되돌릴 것이 없습니다 — 목록을 다시 불러왔습니다: ' + title(w)
               : '이미 닫힌 요청입니다 — 목록을 다시 불러왔습니다: ' + title(w));
        });
      }
      paint(); b.focus();
    }).catch(function (e) { b.disabled = false; note('처리하지 못했습니다: ' + String(e && e.message || e)); });
  });
  paint();
  return row;
}
function oldList(head) {
  var data = D;
  var box = el('div', 'gx-olist'), list = D.wait_old_list || [], more = 0, i;
  for (i = 0; i < list.length; i++) box.appendChild(oldRow(list[i], head, data));
  for (i = 0; i < list.length; i++) if (!list[i].done) more++;
  if (D.wait_old > more) box.appendChild(el('div', 'gx-cl', '그 밖 ' + (D.wait_old - more) + '개는 목록에 싣지 않았습니다.'));
  box.appendChild(el('div', 'gx-cl dim', '한꺼번에 내리기: mailkb waiting --done-older ' + D.wait_days));
  return box;
}
function obsText() {
  var ob = D.obs || {};
  obsBox.textContent = ob.recv ? '별 ' + ob.stars + ' · 테두리 ' + (S.n - S.nR) + '자리에 ' + ob.tail + '명, 받은 메일의 ' +
    Math.round(ob.tail_mails / ob.recv * 100) + '%(' + ob.tail_mails + '통) · 내 주소 없는 수신 ' + ob.noaddr +
    '통 · 안 그린 주소 ' + ob.passers + '개 · 처리함 ' + (ob.handled || 0) + '개 · 쏠림 전체 ' + S.lean.toFixed(2) +
    ' / 가까운 ' + S.shown + '명 ' + S.leanTop.toFixed(2) : '';
}
function select(h) {
  sel = h; card.textContent = '';
  if (!h) { card.hidden = true; tgtGoal = [0, 0, 0]; oldOpen = false; return; }
  var close = el('button', 'gx-x', '×'); close.type = 'button'; close.setAttribute('aria-label', '닫기');
  close.addEventListener('click', function () { select(null); cv.focus(); });   // 초점을 화면 안에 둔다
  card.appendChild(close);
  var href = null, linkText = '';
  if (h.k === 'n') {
    var nd = D.nodes[h.i];
    card.appendChild(el('div', 'gx-ct', nd.n));
    if (h.i === 0) {
      card.appendChild(el('div', 'gx-cl', '이 기간에 받은 메일 ' + S.recvAt[S.M] + '통 · 보낸 메일 ' + S.sentAt[S.M] + '통'));
      card.appendChild(el('div', 'gx-cl', '내 답을 기다리는 스레드 ' + (S.comets.length + (D.wait_more || 0)) + '개'));
      if (D.wait_old || (D.wait_old_list || []).length) {
        var head = el('div', 'gx-cl', oldHeadText());
        card.appendChild(head);
        if (oldOpen) card.appendChild(oldList(head));
        else {
          var more = el('button', 'gx-btn', '묵은 요청 보기'); more.type = 'button';
          more.addEventListener('click', function () {
            oldOpen = true; select({k: 'n', i: 0});
            var first = card.querySelector('.gx-olist a'); if (first) first.focus();
          });
          card.appendChild(more);
        }
      }
    } else if (nd.oth) {
      card.appendChild(el('div', 'gx-cl', '메일이 적어 이 자리에 묶은 ' + nd.c + '명입니다.'));
      card.appendChild(el('div', 'gx-cl', '이 기간에 받은 메일 ' + S.fromThem[h.i] + '통 · 내가 보낸 메일 ' + S.toThem[h.i] + '통'));
    } else {
      card.appendChild(el('div', 'gx-cl', '이 기간에 이 사람에게서 받은 메일 ' + S.fromThem[h.i] + '통'));
      card.appendChild(el('div', 'gx-cl', '내가 이 사람에게 보낸 메일 ' + S.toThem[h.i] + '통'));
      if (S.waitOf[h.i]) card.appendChild(el('div', 'gx-cl hot', '내 답을 기다리는 스레드 ' + S.waitOf[h.i] + '개'));
      if (nd.bot) card.appendChild(el('div', 'gx-cl', '자동 발송 주소입니다.'));
      if (nd.a) { href = '/person?addr=' + encodeURIComponent(nd.a); linkText = '인물 화면 열기 →'; }
    }
    tgtGoal = [S.pos[h.i * 3], S.pos[h.i * 3 + 1], S.pos[h.i * 3 + 2]];
  } else {
    var w = S.comets[h.i].d;
    card.appendChild(el('div', 'gx-ct', w.s || '(제목 없음)'));
    card.appendChild(el('div', 'gx-cl hot', (w.p > 0 ? name(w.p) + ' · ' : '') + w.d + '일째 내 답을 기다립니다.'));
    if (w.tid) { href = '/thread/' + w.tid; linkText = '스레드 열기 →'; }
    tgtGoal = [0, 0, 0];
  }
  if (href) { var a = el('a', 'gx-go', linkText); a.href = href; card.appendChild(a); }
  if (h.k === 'c' && S.comets[h.i].d.tid) card.appendChild(cometDone(S.comets[h.i].d));
  card.hidden = false;
}

// ───────────────────────────────────────────────────────────── 한 프레임
var last = 0, raf = 0, dead = false, skip = false, lastMove = -10;
var fpsN = 0, fpsMs = 0, fpsT = 0, flying = 0;
function frame(now) {
  raf = requestAnimationFrame(frame);
  if (!S || dead) return;
  // 다 본 뒤('지금') 손을 떼고 있으면 한 장 걸러 그린다 — 열어 둔 채 일하는 동안의
  // GPU·배터리를 절반으로. 혜성이 도는 속도로는 눈에 띄지 않는다.
  if (ended && !drag && clock - lastMove > 4 && (skip = !skip)) return;
  var t0 = performance.now();
  try { draw(now); } catch (e) { dead = true; fail('은하를 그리다 오류가 났습니다.', String(e && e.message || e)); }
  if (fpsBox.hidden) return;
  fpsN++; fpsMs += performance.now() - t0;
  if (!fpsT) { fpsT = now; fpsBox.textContent = '재는 중…'; return; }
  if (now - fpsT >= 1000) {
    fpsBox.textContent = '화면 ' + Math.round(fpsN * 1000 / (now - fpsT)) + '장/초 · 그리기 ' +
      (fpsMs / fpsN).toFixed(1) + 'ms · 날고 있는 줄기 ' + flying + ' · 메일 ' + S.M +
      ' · 줄기 내 것 ' + S.nMine + ' / 남 ' + S.nOth;
    fpsN = 0; fpsMs = 0; fpsT = now;
  }
}
function draw(now) {
  var dt = Math.min(.1, Math.max(0, (now - last) / 1000)); last = now;
  var s = S, i, n = s.n;
  clock += dt;
  if (playing) {
    T += dt * rate;
    if (T >= s.DUR) { T = s.DUR; playing = false; ended = true; updBtn(); }
  }
  while (pSend < s.M && s.wT[pSend] <= T) fire(pSend++);
  while (pLand < s.M && s.wT[pLand] + FLIGHT <= T) land(pLand++);

  resize();
  if (!drag && !REDUCED && clock - lastTouch > 4) yaw += dt * .03;
  for (i = 0; i < 3; i++) tgt[i] += (tgtGoal[i] - tgt[i]) * Math.min(1, dt * 3);
  camera();

  var dg = Math.exp(-dt * 2.2), dh = Math.exp(-dt * 1.1);
  for (i = 0; i < n; i++) s.glow[i] *= dg;
  if (s.glow[0] > .6) s.glow[0] = .6;                // 나는 모든 메일의 끝점이라 따로 묶는다
  if (sel && sel.k === 'n') s.glow[sel.i] = Math.max(s.glow[sel.i], .7);
  if (hover && hover.k === 'n') s.glow[hover.i] = Math.max(s.glow[hover.i], .45);
  for (i = 0; i < s.E; i++) {
    s.heat[i] *= dh;
    var h = s.heat[i], al = s.edges[i][2] + h * .5, o = i * 8;
    var r = .5 + .5 * Math.min(1, h), g = .6 + .1 * Math.min(1, h), b = .95 - .4 * Math.min(1, h);
    s.ecol[o] = s.ecol[o + 4] = r; s.ecol[o + 1] = s.ecol[o + 5] = g; s.ecol[o + 2] = s.ecol[o + 6] = b;
    s.ecol[o + 3] = s.ecol[o + 7] = al;
  }

  var px = cv.height / (2 * Math.tan(FOV / 2));
  gl.viewport(0, 0, cv.width, cv.height);
  gl.disable(gl.DEPTH_TEST); gl.disable(gl.BLEND);
  gl.useProgram(G.bg.p); gl.bindVertexArray(G.bgVao);
  gl.uniform2f(G.bg.u.u_res, cv.width, cv.height); gl.uniform3f(G.bg.u.u_cam, yaw, pitch, clock);
  gl.drawArrays(gl.TRIANGLES, 0, 3);

  gl.enable(gl.BLEND); gl.blendFunc(gl.ONE, gl.ONE);
  function common(P) {
    gl.useProgram(P.p); gl.uniformMatrix4fv(P.u.u_vp, false, VP);
    gl.uniform1f(P.u.u_clock, clock); gl.uniform1f(P.u.u_dpr, dpr); gl.uniform1f(P.u.u_px, px);
    gl.uniform1f(P.u.u_time, T);
  }
  common(G.sky);
  gl.uniform1f(G.sky.u.u_mode, 0); gl.bindVertexArray(G.skyVao); gl.drawArrays(gl.POINTS, 0, G.skyN);
  gl.uniform1f(G.sky.u.u_mode, 1); gl.bindVertexArray(G.dustVao); gl.drawArrays(gl.POINTS, 0, G.dustN);

  if (s.E) {
    gl.useProgram(G.edge.p); gl.uniformMatrix4fv(G.edge.u.u_vp, false, VP);
    gl.bindVertexArray(s.edgeVao);
    gl.bindBuffer(gl.ARRAY_BUFFER, s.ecolBuf); gl.bufferSubData(gl.ARRAY_BUFFER, 0, s.ecol);
    gl.drawArrays(gl.LINES, 0, s.E * 2);
  }
  if (s.comets.length) {
    common(G.comet); gl.bindVertexArray(s.cometVao);
    gl.drawArraysInstanced(gl.POINTS, 0, CTRAIL, s.comets.length);
  }
  if (s.instN) {                                   // 지금 날고 있는 구간만 그린다
    var first = lower(s.instT0, s.instN, T - FLIGHT * (1 + TRAIL * TRSP) - .05);
    var cnt = lower(s.instT0, s.instN, T) - first;
    flying = Math.max(0, cnt);
    if (cnt > 0) {
      common(G.mail); gl.uniform1f(G.mail.u.u_dur, FLIGHT);
      gl.uniform2f(G.mail.u.u_gain, s.gainMe, mineOnly ? 0 : s.gain);
      gl.bindVertexArray(s.mailVao); gl.bindBuffer(gl.ARRAY_BUFFER, s.instBuf);
      var off = first * 40;
      gl.vertexAttribPointer(1, 3, gl.FLOAT, false, 40, off);
      gl.vertexAttribPointer(2, 3, gl.FLOAT, false, 40, off + 12);
      gl.vertexAttribPointer(3, 4, gl.FLOAT, false, 40, off + 24);
      gl.drawArraysInstanced(gl.POINTS, 0, TRAIL, cnt);
    }
  }
  common(G.node); gl.bindVertexArray(s.nodeVao);
  gl.bindBuffer(gl.ARRAY_BUFFER, s.glowBuf); gl.bufferSubData(gl.ARRAY_BUFFER, 0, s.glow);
  gl.drawArrays(gl.POINTS, 0, n);
  gl.bindVertexArray(null);

  // 이름표
  for (i = 0; i < n; i++) {
    var op = i >= s.nR ? 0 : Math.max(s.always[i] ? .92 : 0, Math.min(1, s.glow[i] * 1.6));   // 테두리 자리는 이름표가 없다
    if (sel && sel.k === 'n' && sel.i === i) op = 1;
    var vis = op > .03 && proj(s.pos[i * 3], s.pos[i * 3 + 1], s.pos[i * 3 + 2]);
    if (!vis) { if (s.lbOp[i] !== 0) { s.lb[i].style.opacity = '0'; s.lbOp[i] = 0; } continue; }
    var rad = s.cs[i * 4 + 3] * (H / (2 * Math.tan(FOV / 2))) / pj[2] * .1;
    s.lb[i].style.transform = 'translate(' + (pj[0] + rad + 5).toFixed(1) + 'px,' + (pj[1] - 8).toFixed(1) + 'px)';
    var q = Math.round(op * 20) / 20;
    if (s.lbOp[i] !== q) { s.lb[i].style.opacity = String(q); s.lbOp[i] = q; }
  }

  // 머리글
  var dte = new Date(s.base.getTime() + (s.M ? s.mm[Math.max(0, pSend - 1)] : 0) * 60000);
  var ds = (dte.getMonth() + 1) + '월 ' + dte.getDate() + '일 (' + DOW[dte.getDay()] + ') ' +
           pad(dte.getHours()) + ':' + pad(dte.getMinutes());
  if (ended) ds = (dte.getMonth() + 1) + '월 ' + dte.getDate() + '일 (' + DOW[dte.getDay()] + ') · 지금';
  if (ds !== lastDate) { hDate.textContent = ds; lastDate = ds; }
  var sub = '받은 메일 ' + s.recvAt[pSend] + ' · 보낸 메일 ' + s.sentAt[pSend] +
            ' · 내 답을 기다리는 스레드 ' + lower(s.bornSorted, s.bornSorted.length, T) +
            (ended && D.wait_more ? ' (그 밖 ' + D.wait_more + '개)' : '') +
            (ended && D.wait_old ? ' · ' + D.wait_days + '일 넘게 묵은 ' + D.wait_old + '개는 뺌' : '') + s.tail;
  if (sub !== lastHud) { hSub.textContent = sub; lastHud = sub; }
  if (document.activeElement !== rng) rng.value = String(Math.round(T / s.DUR * 1000));

  // 가리킨 것
  if (ptr && !drag) {
    var hv = pick(ptr[0], ptr[1]);
    if ((hv && hv.k) !== (hover && hover.k) || (hv && hv.i) !== (hover && hover.i)) {
      hover = hv; cv.style.cursor = hv ? 'pointer' : 'grab';
      if (hv) { tip.textContent = describe(hv); tip.hidden = false; } else tip.hidden = true;
    }
    if (hover) {
      tip.style.transform = 'translate(' + Math.min(W - tip.offsetWidth - 8, ptr[0] + 14) + 'px,' +
                            Math.min(H - 40, ptr[1] + 16) + 'px)';
    }
  }
}

// ───────────────────────────────────────────────────────────── 조작
var drag = null;
cv.addEventListener('pointerdown', function (e) {
  drag = {x: e.clientX, y: e.clientY, moved: 0};
  cv.setPointerCapture(e.pointerId); cv.style.cursor = 'grabbing'; tip.hidden = true; hover = null;
});
cv.addEventListener('pointermove', function (e) {
  var r = cv.getBoundingClientRect();
  ptr = [e.clientX - r.left, e.clientY - r.top]; lastMove = clock;
  if (!drag) return;
  var dx = e.clientX - drag.x, dy = e.clientY - drag.y;
  drag.x = e.clientX; drag.y = e.clientY; drag.moved += Math.abs(dx) + Math.abs(dy);
  yaw -= dx * .005; pitch = Math.max(.06, Math.min(1.45, pitch + dy * .004));
  lastTouch = clock;
});
cv.addEventListener('pointerup', function (e) {
  var d = drag; drag = null; cv.style.cursor = 'grab';
  if (d && d.moved < 5) {
    var r = cv.getBoundingClientRect();
    select(pick(e.clientX - r.left, e.clientY - r.top));
  }
});
cv.addEventListener('pointerleave', function () { ptr = null; hover = null; tip.hidden = true; });
cv.addEventListener('wheel', function (e) {
  e.preventDefault();
  dist = Math.max(4, Math.min(34, dist * Math.exp(e.deltaY * .001)));
  lastTouch = lastMove = clock;
}, {passive: false});
function toggle() {
  if (!S) return;
  if (ended) { seek(0); playing = true; } else playing = !playing;
  updBtn();
}
btn.addEventListener('click', toggle);
rng.addEventListener('input', function () { if (S) { seek(rng.value / 1000 * S.DUR); updBtn(); } });
speed.addEventListener('change', function () { rate = parseFloat(speed.value) || 1; });
spanSel.addEventListener('change', function () { load(parseInt(spanSel.value, 10) || 30); });
function toggleMine() { mineOnly = !mineOnly; updMine(); lastMove = clock; }
mineBtn.addEventListener('click', toggleMine);
root.addEventListener('keydown', function (e) {
  var tag = e.target && e.target.tagName;
  // Esc 는 초점이 카드의 단추·링크에 있어도 카드를 닫는다(처리함을 누르면 초점이 카드 안에 남는다)
  if (e.key === 'Escape' && S && !card.hidden && tag !== 'SELECT' && tag !== 'INPUT') {
    e.preventDefault(); select(null); cv.focus(); return;
  }
  if (tag === 'SELECT' || tag === 'INPUT' || tag === 'BUTTON' || tag === 'A' || !S) return;
  if (e.key === ' ') { e.preventDefault(); toggle(); }
  else if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {            // 하루씩
    e.preventDefault();
    var k = lower(S.dayT, S.dayT.length, T + 1e-3);
    seek(e.key === 'ArrowRight' ? S.dayT[Math.min(S.dayT.length - 1, k)] : S.dayT[Math.max(0, k - 2)]);
    updBtn();
  } else if (e.code === 'KeyM' || e.key === 'm' || e.key === 'M') toggleMine();   // code: 한글 입력 상태에서도
  else if (e.key === 'Escape') select(null);
});
cv.addEventListener('webglcontextlost', function (e) {
  e.preventDefault(); S = null;
  fail('그래픽 장치와 연결이 끊겼습니다.', '곧 다시 그립니다. 계속 이 상태면 화면을 새로 고치십시오.');
});
cv.addEventListener('webglcontextrestored', function () {
  try { G = gpuInit(); if (D) build(D); err.hidden = !!(D && D.mails.length); }
  catch (e) { fail('은하를 다시 그리지 못했습니다.', String(e && e.message || e)); }
});

// ───────────────────────────────────────────────────────────── 자료 받기
function getJson(days) {
  return fetch(root.dataset.src + (days ? '?days=' + days : ''), {credentials: 'same-origin'}).then(function (r) {
    if (!r.ok) throw new Error('서버 응답 ' + r.status);
    return r.json();
  });
}
function load(days) {                    // days 없음 = 서버가 메일 양을 보고 기간을 고른다
  if (!root.dataset.src) return;
  var g = dataGen;
  getJson(days).then(function (data) {
    if (g !== dataGen) { load(days); return; }       // 받는 사이 무언가를 내렸다 — 낡은 자료로 그리지 않는다
    build(data);
  }).catch(function (e) {
    fail('메일 자료를 받지 못했습니다.', String(e && e.message || e));
  });
}
function note(text) {
  ticker.insertBefore(el('div', 'gx-tk new', text), ticker.firstChild);
}

/* 새 메일 — 60초마다 /latest 토큰(가벼운 조회 한 번)만 묻고, **바뀌었을 때만** 자료를
   다시 받는다. 재생 중에는 건드리지 않고 표시만 해 뒀다가(stale) 다 본 뒤에 받는다.
   새로 온 메일이 있으면 그 지점부터 이어 재생한다 — 그 메일들만 그 자리에서 난다. */
var lastTok = null, stale = false, pollFail = 0;
function waitKey(d) { return d.wait.map(function (w) { return w.tid; }).join(','); }
function refresh() {
  if (!S || !D) return;
  stale = false;
  var g = dataGen;
  getJson(D.days).then(function (data) {
    if (g !== dataGen) { stale = true; return; }                       // 그새 처리함을 눌렀다 — 이 자료는 낡았다
    if (!S || !ended || !card.hidden) { stale = true; return; }        // 그새 다시 재생을 눌렀거나 카드를 열었다
    var lastAbs = S.base.getTime() + (S.M ? S.mm[S.M - 1] : 0) * 60000;
    var nb = parseLocal(data.t0).getTime(), first = -1, i;
    for (i = 0; i < data.mails.length; i++) if (nb + data.mails[i][0] * 60000 > lastAbs) { first = i; break; }
    if (first < 0 && waitKey(data) === waitKey(D)) return;             // 달라진 것이 없다
    var keepYaw = yaw, keepPitch = pitch, keepDist = dist;
    build(data); yaw = keepYaw; pitch = keepPitch; dist = keepDist;
    if (first < 0) { seek(S.DUR); playing = false; updBtn(); return; } // 혜성만 바뀌었다
    seek(Math.max(0, S.wT[first] - .4)); playing = true; updBtn();
    note('새 메일 ' + (data.mails.length - first) + '통이 도착했습니다');
  }).catch(function () { stale = true; });                             // 다음 번에 다시
}
function checkFresh() {
  if (document.hidden) return;
  fetch('/latest?_=' + Date.now()).then(function (r) { return r.text(); }).then(function (tok) {
    pollFail = 0;
    if (lastTok === null) { lastTok = tok; return; }                   // 첫 호출 = 기준선
    if (tok !== lastTok) { lastTok = tok; stale = true; }
    // 카드를 열어 둔 동안은 다시 그리지 않는다 — 다시 그리면 카드가 닫혀, 목록을 보며
    // 하나씩 내리던 손이 끊긴다. 닫으면 다음 확인 때 받는다.
    if (stale && ended && card.hidden) refresh();
  }).catch(function (e) {
    if (++pollFail === 3) note('새 메일 확인이 끊겼습니다: ' + String(e && e.message || e));
  });
}

try {
  G = gpuInit();
  resize();
  if (root.dataset.src) {
    load(parseInt(QS.get('days'), 10) || 0);
    checkFresh();
    setInterval(checkFresh, 60000);
    /* 자동 동기화 — app.js 와 같은 호출이다. 전폭 화면에는 app.js 가 없어서, 이 화면만
       열어 두면 Outlook 수집이 멈춘다(새 메일이 날아들 일이 없다). 0 = 끔. */
    fetch('/syncmin').then(function (r) { return r.text(); }).then(function (v) {
      var min = parseInt(v, 10);
      if (!(min > 0)) return;
      setInterval(function () {
        fetch('/autosync', {method: 'POST', headers: {'X-Requested-With': 'fetch'}}).catch(function () {});
      }, min * 60000);
    }).catch(function () {});
  }
  raf = requestAnimationFrame(function (t) { last = t; frame(t); });
} catch (e) {
  fail('은하를 준비하다 오류가 났습니다.', String(e && e.message || e));
}
})();
"""
