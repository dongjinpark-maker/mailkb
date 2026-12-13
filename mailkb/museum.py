"""사라진 단어 박물관 — 한때 자주 쓰다가 오래 나오지 않은 낱말 (통계 › 사라진 단어).

AI 를 부르지 않는다. 낱말은 어휘 지도와 같은 토큰화(`terms.extract_features`)로
메일 제목과 새 본문에서 뽑고, **그 낱말이 나온 메일 수**를 달마다 센다. 한때 자주
쓰였는데 메일함의 마지막 메일 뒤로 `GONE_DAYS` 일 넘게 안 나온 것이 전시품이다.

**세는 일은 화면이 아니라 배경 잡이 한다** — 쓰는 곳은 `refresh` 하나다.
전 기간 본문을 낱말로 쪼개는 값은 메일 수에 비례한다(가상 메일함 실측 — 조사가 붙은
본문 평균 880자 1만 통에 5초, 5만 통에 34초). 요청 스레드에서 돌리면 단일 스레드 서버가
그동안 멈추고, 동기화 경로에 넣으면 Outlook 수집이 그만큼 길어진다. 그래서 web 의
박물관 잡이 따로 센다: 한 번 세어 `word_life` 에 저장하고, 그 뒤로는 도착
순번(`ingest_seq`)이 워터마크보다 큰 새 메일만 더한다(불변식 8 — `id` 는 순서가
아니다). 표도 그때 만든다 — `Store` 는 이 표들을 모른다. 잡은 앱을 켠 조금 뒤에
스스로 한 번 돌아 미리 세어 둔다(`web._museum_warmup` — 박물관을 여는 순간에 세면
그 시간을 진행 화면 앞에서 보낸다. 끄려면 `[museum] precount = false`).

화면(`render`·`entry_card`)은 **읽기만 한다**(불변식 9). 뒤처졌는지는 `is_current` 가
읽기로 판별하고, 맞추는 일은 web 쪽 잡이 `refresh` 를 불러 한다.

'지금'은 벽시계가 아니라 **메일함의 마지막 메일 날짜**다(`_asof`). 며칠 동기화를
안 한 메일함에서 벽시계로 재면 모든 낱말이 사라진 것으로 보인다.

남는 한계(화면 아래에도 적는다):
  · 형태소 분석이 아니라 조사·어미를 벗긴 토큰이다 — 같은 말의 다른 꼴이 따로 세진다.
  · 해마다 돌아오는 말(연말정산·워크숍)은 그 사이에 전시됐다가 다시 나오면 내려간다.
  · 인용 재절단(`_reclean_quotes`)으로 본문이 바뀐 메일은 다시 세지 않는다.
  · 기준 숫자(`MIN_*`·`GONE_DAYS`)는 가상 메일로만 맞춘 값이다 — 실제 메일함 미검증.
"""

from __future__ import annotations

import calendar
import html
import json
import math
import re
import sqlite3
import urllib.parse
from collections import Counter
from datetime import date, timedelta

from . import report, terms
from .clean import normalize_subject

VERSION = 1            # 세는 규칙·저장 모양이 바뀌면 올린다 — 다음에 열 때 처음부터 다시 센다

AXIS_MONTHS = 18       # 띠를 그리는 기간. 한 해의 주기를 한 번 넘기고 반년 더
MIN_AXIS_MONTHS = 6    # 메일이 몇 달치뿐이어도 축이 이보다 짧아지지는 않는다
GONE_DAYS = 60         # 이만큼 안 나오면 전시품
GONE_CHOICES = (60, 120, 365)
FADE_DAYS = 30         # 이만큼 안 나오면 '조용해지는 중'
MIN_TOTAL = 5          # 나온 메일이 이보다 적으면 '한때 자주'가 아니다
MIN_SPAN_DAYS = 14     # 처음과 마지막 사이가 이보다 짧으면 하루 이틀의 소동이다
MIN_PER_WEEK = 1.0     # 살아 있는 동안 평균 주 1통은 나왔어야 '자주'다 — 드문드문 쓰는
                       # 흔한 말이 우연히 두 달 비었을 때 걸리지 않게 한다
MIN_THREADS = 2        # 스레드 하나에서만 나온 말은 그 스레드의 제목이지 업무 낱말이 아니다
HALL_ROWS = 24         # 전시품 수(나온 메일이 많은 순으로 고른다)
FADING_ROWS = 6
PHRASE_SHARE = 0.8     # 낱말이 나온 메일의 이 비율 이상에서 같은 낱말과 붙어 나오면 두 낱말로 부른다
PHRASE_MIN = 3
KIN_SHARE = 0.5        # 나온 메일이 이만큼 겹치면(자카드) 같은 이야기다 — 한 줄로 걸고 이름만 곁들인다
KIN_SHOW = 6
WHO_MAX = 3
LAST_KEEP, PEAK_KEEP = 6, 8      # 설명판에 걸 메일 번호 — 숨긴 스레드를 건너뛸 여유분 포함
PEAK_SHOW = 3

_BATCH = 2000          # 한 번에 읽는 메일 수
_FLUSH = 10000         # 이만큼 세고 한 번 저장한다 — 쓰기 잠금을 짧게, 중간에 꺼져도 이어서
_CAND_LIMIT = 600      # 후보 조회 상한(나온 메일이 많은 순)
_ROUND_CAP = 120       # 한 번에 살펴보는 후보 수
_ROUNDS = 4            # 살펴보기를 되풀이하는 상한 — 한 번이 전 기간 본문 한 번 읽기다
_TOKEN_MAX = 40        # 이보다 긴 토큰은 낱말이 아니다(인코딩된 문자열·해시)
_STATE_KEY = "museum_state"

_DDL = """
CREATE TABLE IF NOT EXISTS word_life (
    term     TEXT PRIMARY KEY,   -- 정규형(영문은 소문자)
    first_on TEXT NOT NULL,      -- 'YYYY-MM-DD'
    last_on  TEXT NOT NULL,
    total    INTEGER NOT NULL,   -- 이 낱말이 나온 메일 수
    months   TEXT NOT NULL       -- 'YYYY-MM:3,,12' 첫 달 + 그 달부터의 달별 메일 수(0 은 빈칸)
) WITHOUT ROWID;
CREATE INDEX IF NOT EXISTS idx_word_life_last ON word_life(last_on);
CREATE TABLE IF NOT EXISTS word_exhibits (
    term   TEXT PRIMARY KEY,
    basis  TEXT NOT NULL,        -- 'total:last_on' — 낱말 행이 바뀌면(다시 나왔다) 무효
    detail TEXT NOT NULL         -- JSON. 걸지 않기로 한 낱말은 {"skip": 이유}
) WITHOUT ROWID;
"""


# ------------------------------------------------------------------ 날짜

def _ym_add(ym: str, n: int) -> str:
    k = int(ym[:4]) * 12 + int(ym[5:7]) - 1 + n
    return f"{k // 12:04d}-{k % 12 + 1:02d}"


def _ym_gap(a: str, b: str) -> int:
    """a 달에서 b 달까지 몇 달인가(b 가 뒤면 양수)."""
    return (int(b[:4]) - int(a[:4])) * 12 + int(b[5:7]) - int(a[5:7])


def _day_gap(a: str, b: str) -> int:
    return (date.fromisoformat(b) - date.fromisoformat(a)).days


def _valid_day(day: str) -> bool:
    try:
        date.fromisoformat(day)
    except ValueError:
        return False
    return len(day) == 10


def _dot(day: str) -> str:
    return day.replace("-", ".")


# ------------------------------------------------------------------ 상태·판별(읽기)

def _max_seq(db) -> int:
    row = db.execute("SELECT COALESCE(MAX(ingest_seq), 0) FROM messages").fetchone()
    return int(row[0] or 0)


def _asof(db, today: str) -> str:
    """'지금'으로 삼는 날 — 메일함의 마지막 메일 날짜. 날짜가 어긋난 메일이 미래에
    있어도 오늘을 넘지 않는다. 메일이 없으면 빈 문자열."""
    row = db.execute(
        "SELECT MAX(sent_on) FROM messages WHERE sent_on != ''").fetchone()
    day = (row[0] or "")[:10] if row else ""
    if not _valid_day(day):
        return ""
    return min(day, today)


def _noise_surface(cfg) -> list:
    """노이즈 판정이 의존하는 설정 — `web._noise_config_version` 과 같은 표면이어야
    한다(테스트가 맞춘다). 자동 발송 메일은 세지 않으므로, 이게 바뀌면 처음부터 다시 센다."""
    return [list(cfg.ignore_senders), list(cfg.blocked_senders),
            list(cfg.internal_domains), list(cfg.subject_noise_strong),
            list(cfg.opt("filters", "external_allowlist", default=None) or [])]


def _fingerprint(cfg) -> str:
    return json.dumps([VERSION, _TOKEN_MAX, _noise_surface(cfg)],
                      ensure_ascii=False, sort_keys=True)


def _state(db) -> dict | None:
    try:
        row = db.execute("SELECT value FROM sync_state WHERE key=?",
                         (_STATE_KEY,)).fetchone()
    except sqlite3.OperationalError:
        return None
    if not row or not row[0]:
        return None
    try:
        st = json.loads(row[0])
    except ValueError:
        return None
    return st if isinstance(st, dict) else None


def _has_tables(db) -> bool:
    n = db.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table' "
                   "AND name IN ('word_life', 'word_exhibits')").fetchone()[0]
    return n == 2


def _built(db) -> dict | None:
    """한 번이라도 끝까지 센 상태 — 화면이 그릴 수 있다는 뜻이다."""
    st = _state(db)
    if not st or not st.get("done") or st.get("v") != VERSION or not _has_tables(db):
        return None
    return st


def has_index(store) -> bool:
    return _built(store.db) is not None


def is_current(store, cfg, today: str) -> bool:
    """저장된 집계가 지금 메일함·설정과 맞는가 — **읽기만 한다.**"""
    db = store.db
    asof = _asof(db, today)
    if not asof:
        return True                     # 메일이 없으면 셀 것도 없다
    st = _built(db)
    # seq 는 '여기까지 셌다'이고 upto 는 '여기까지 세고 전시 목록도 맞췄다'이다. 세기만
    # 저장되고 고르다 꺼진 경우를 seq 로 판별하면 영영 다시 고르지 않는다.
    return bool(st and st.get("fp") == _fingerprint(cfg)
                and st.get("upto") == _max_seq(db) and st.get("asof") == asof)


# ------------------------------------------------------------------ 낱말

class _Noise:
    """세지 않는 메일인가 — 자동 발송·차단·시스템 제목. 내가 보낸 것은 언제나 센다.

    판정을 기억해 둔다 — 같은 발신자·같은 제목을 전 기간에 걸쳐 수만 번 묻는다.
    """

    def __init__(self, cfg) -> None:
        self._cfg = cfg
        self._addr: dict[str, bool] = {}
        self._subject: dict[str, bool] = {}

    def __call__(self, sender_addr: str, subject: str, is_sent) -> bool:
        if is_sent:
            return False
        addr = sender_addr or ""
        hit = self._addr.get(addr)
        if hit is None:
            hit = self._addr[addr] = bool(self._cfg.is_noise(addr))
        if hit:
            return True
        subject = subject or ""
        hit = self._subject.get(subject)
        if hit is None:
            if len(self._subject) >= 50_000:
                self._subject.clear()
            hit = self._subject[subject] = bool(
                self._cfg.is_noise_subject_strong(subject))
        return hit


# 서술형 꼴 — 토큰화는 조사와 경어체 어미만 벗긴다(`report._stem`). `줄었습니다`·
# `보냈으나` 같은 활용형은 그대로 남는데, 이런 말은 누구나 가끔 쓰므로 우연히 두 달
# 비면 전시품처럼 보인다. 명사가 이렇게 끝나는 일이 드문 꼴만 고른다(`종합`·`도입`·
# `학습` 이 있어 `합`·`입`·`습` 은 넣지 않았다).
_PREDICATE_RX = re.compile(
    r"(니다|니까|세요|에요|예요|어요|아요|네요|군요|지요|았|었|였|했|겠"
    r"|하여|하게|하고|하는|하면|하며|해서|해야|되어|되는|되면|드리|드려|바랍"
    r"|인데|는데|지만|으나|으며|이며|이고|라고|다고|라는|다는)$")


def _shape_ok(term: str) -> bool:
    """낱말 꼴. 숫자가 절반을 넘는 영문 토큰(판 번호·일련번호·날짜)은 전시하지 않는다 —
    끝난 건마다 하나씩 생겨 박물관을 덮는다. `NPX-200` 은 남고 `PRJ-12345` 는 빠진다.
    한글은 서술형 꼴을 뺀다."""
    if not term or len(term) > _TOKEN_MAX:
        return False
    if term[0].isascii():
        alnum = [c for c in term if c.isalnum()]
        digits = sum(1 for c in alnum if c.isdigit())
        return bool(alnum) and digits * 2 <= len(alnum)
    # 끝 글자의 받침이 ㅆ 이면 과거·추측의 서술어다(`올랐`·`좁혔`·`됐`·`하겠`) —
    # 경어체 어미를 벗기고 남은 꼴이고, 그렇게 끝나는 명사는 없다.
    last = ord(term[-1])
    if 0xAC00 <= last <= 0xD7A3 and (last - 0xAC00) % 28 == 20:
        return False
    return not _PREDICATE_RX.search(term)


def _dense(total: int, first: str, last: str) -> bool:
    """살아 있는 동안 자주 나왔는가 — 기간이 MIN_SPAN_DAYS 이상이고 평균 주 MIN_PER_WEEK 통 이상."""
    span = _day_gap(first, last)
    return span >= MIN_SPAN_DAYS and total * 7 >= MIN_PER_WEEK * span


def _stop(store, cfg) -> tuple[frozenset, frozenset]:
    """(낱말 불용어, 전시 이름 불용어). 사람 이름·내 이름·설정의 추가 불용어.

    세는 단계가 아니라 **고르는 단계**에서 건다 — 이름과 불용어는 바뀌는 값이라
    집계에 굳히면 바뀔 때마다 처음부터 다시 세야 한다(`terms.extract_features` 와 같은 이유).
    """
    mine = [str(s) for s in (cfg.opt("museum", "stop", default=[]) or [])]
    extra = [n for n in (cfg.my_names or []) if n]
    extra += [a.split("@")[0] for a in (cfg.my_addresses or [])]
    extra += [str(s) for s in (cfg.opt("dossier", "word_stop_extra", default=[]) or [])]
    ctx = terms.analysis_context(store.word_people_names(), extra + mine)
    words = frozenset(ctx["global_stop"]) | frozenset(ctx["all_person_tokens"])
    return words, frozenset(s.strip().lower() for s in mine if s.strip())


def _word_ok(term: str, stop: frozenset) -> bool:
    return _shape_ok(term) and term not in stop and term.lower() not in stop


class _Lexer:
    """메일 → 문장별 낱말. `terms.extract_features` 와 **같은 낱말**을 낸다(테스트가 맞춘다).

    따로 둔 까닭은 값이다. 어휘 지도용 추출은 낱말마다 어간을 다시 계산하고 표기 집계를
    만든다 — 전 기간을 세는 데는 실측 0.77ms/통이 들었다. 같은 토큰은 같은 어간이므로
    계산을 기억해 두면 되풀이가 사전 조회 한 번이 된다.
    """

    def __init__(self) -> None:
        self._memo: dict[str, tuple | None] = {}    # 토큰 → (정규형, 표기) | None
        self._keys: dict[str, str] = {}             # 토큰 → 정규형("" 이면 세지 않는 토큰)

    def _one(self, token: str):
        hit = self._memo.get(token, 0)
        if hit != 0:
            return hit
        shown = report._stem(token)
        key = shown.lower() if shown and shown[0].isascii() else shown
        out = (None if len(key) < 2 or key in report.WORD_STOP
               or key.lower() in report.WORD_STOP else (key, shown))
        if len(self._memo) >= 400_000:      # 끝없이 자라지 않게 — 비우면 다시 계산할 뿐이다
            self._memo.clear()
            self._keys.clear()
        self._memo[token] = out
        return out

    def _part(self, text: str) -> list[list[tuple]]:
        out = []
        memo = self._memo
        body = report._URL_RX.sub(" ", terms._strip_signature(text))
        for sentence in terms._SENTENCE_RX.split(body):
            row = []
            for token in report._WORD_RX.findall(sentence):
                hit = memo.get(token, 0)
                if hit == 0:
                    hit = self._one(token)
                if hit is not None:
                    row.append(hit)
            if row:
                out.append(row)
        return out

    def split(self, body: str, subject: str) -> tuple[list, list]:
        """(제목의 문장들, 본문의 문장들) — 문장은 (정규형, 표기)의 목록."""
        return self._part(normalize_subject(subject or "")), self._part(body or "")

    def keys(self, body: str, subject: str) -> set[str]:
        """이 메일에 나온 낱말(정규형) — 한 메일에 여러 번 나와도 한 번.

        세는 데는 문장의 차례가 필요 없다. 문장 경계를 줄바꿈으로 바꿔 한 번에 찾고
        (낱말은 줄바꿈을 넘지 못하므로 `split` 과 같은 토큰이 나온다), 토큰 → 정규형은
        사전 조회를 통째로 돌린다 — 메일 수 × 낱말 수만큼의 파이썬 반복을 피한다.
        """
        known = self._keys
        out: set = set()
        for text in (normalize_subject(subject or ""), body or ""):
            if not text:
                continue
            flat = terms._SENTENCE_RX.sub(
                "\n", report._URL_RX.sub(" ", terms._strip_signature(text)))
            tokens = set(report._WORD_RX.findall(flat))
            got = set(map(known.get, tokens))
            if None in got:                 # 처음 보는 토큰이 있다 — 그것만 계산한다
                for token in tokens:
                    if token not in known:
                        hit = self._one(token)
                        known[token] = (hit[0] if hit is not None
                                        and len(hit[0]) <= _TOKEN_MAX else "")
                got = set(map(known.get, tokens))
            out |= got
        out.discard("")
        out.discard(None)
        return out


def _mi(ym: str) -> int:
    return int(ym[:4]) * 12 + int(ym[5:7]) - 1


def _ym(mi: int) -> str:
    return f"{mi // 12:04d}-{mi % 12 + 1:02d}"


def _parse_months(text: str) -> dict[int, int]:
    """'2025-07:3,,12' → {달 번호: 메일 수}. 달 번호는 연×12+월-1."""
    ym, sep, rest = (text or "").partition(":")
    if not sep or len(ym) != 7:
        return {}
    base = _mi(ym)
    return {base + i: int(part) for i, part in enumerate(rest.split(","))
            if part.isdigit() and part != "0"}


def _fmt_months(months: dict[int, int]) -> str:
    if not months:
        return ""
    first, last = min(months), max(months)
    return _ym(first) + ":" + ",".join(
        str(months.get(mi) or "") for mi in range(first, last + 1))


# ------------------------------------------------------------------ 세기(쓰기)

def _save_state(db, st: dict) -> None:
    db.execute(
        "INSERT INTO sync_state(key, value) VALUES(?, ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (_STATE_KEY, json.dumps(st, ensure_ascii=False, sort_keys=True)))


def _merge(db, acc: dict) -> None:
    """이번 묶음에서 센 것을 낱말 행에 더한다."""
    keys = list(acc)
    for pos in range(0, len(keys), 500):
        chunk = keys[pos:pos + 500]
        marks = ",".join("?" * len(chunk))
        have = {r["term"]: r for r in db.execute(
            f"SELECT term, first_on, last_on, months FROM word_life "
            f"WHERE term IN ({marks})", chunk)}
        rows = []
        for term in chunk:
            first, last, months = acc[term]
            old = have.get(term)
            if old is not None:
                first, last = min(first, old["first_on"]), max(last, old["last_on"])
                merged = _parse_months(old["months"])
                for mi, n in months.items():
                    merged[mi] = merged.get(mi, 0) + n
                months = merged
            rows.append((term, first, last, sum(months.values()), _fmt_months(months)))
        db.executemany(
            "INSERT OR REPLACE INTO word_life(term, first_on, last_on, total, months) "
            "VALUES (?, ?, ?, ?, ?)", rows)


def _tally(group: list) -> dict:
    """[(날짜, 낱말 집합)…] → {낱말: [첫 날, 끝 날, {달 번호: 메일 수}]}.

    날짜순으로 늘어놓고 사전을 통째로 덮어쓴다 — 오름차순의 마지막이 끝 날, 내림차순의
    마지막이 첫 날이다. (낱말, 메일) 쌍마다 파이썬에서 비교하던 것을 C 쪽 반복으로 옮겼다.
    """
    group.sort(key=lambda g: g[0])
    last: dict = {}
    counts: dict[int, Counter] = {}
    for day, keys in group:
        last.update(dict.fromkeys(keys, day))
        mi = _mi(day[:7])
        if mi not in counts:
            counts[mi] = Counter()
        counts[mi].update(keys)
    first: dict = {}
    for day, keys in reversed(group):
        first.update(dict.fromkeys(keys, day))
    acc = {term: [first[term], day, {}] for term, day in last.items()}
    for mi, counter in counts.items():
        for term, n in counter.items():
            acc[term][2][mi] = n
    return acc


def _count_new(store, st: dict, today: str, progress, lexer: _Lexer,
               noise: _Noise) -> None:
    """워터마크 뒤에 도착한 메일의 낱말을 센다. _FLUSH 통마다 저장해 중간에 꺼져도 이어 간다."""
    db = store.db
    todo = db.execute("SELECT COUNT(*) FROM messages WHERE ingest_seq > ?",
                      (st["seq"],)).fetchone()[0]
    done, seq = 0, int(st["seq"])
    group: list = []
    pending = 0

    def flush() -> None:
        nonlocal group, pending
        if group:
            first = min(day for day, _keys in group)
            if not st.get("first") or first < st["first"]:
                st["first"] = first
        st["mails"] = int(st.get("mails", 0)) + len(group)
        _merge(db, _tally(group))
        st["seq"] = seq
        _save_state(db, st)
        db.commit()
        group, pending = [], 0

    while True:
        rows = db.execute(
            """SELECT subject, sender_addr, sent_on, is_sent, new_content, ingest_seq
               FROM messages WHERE ingest_seq > ?
               ORDER BY ingest_seq LIMIT ?""", (seq, _BATCH)).fetchall()
        if not rows:
            break
        for r in rows:
            day = (r["sent_on"] or "")[:10]
            if not _valid_day(day) or day < st["since"] or day > today:
                continue
            if noise(r["sender_addr"], r["subject"], r["is_sent"]):
                continue
            group.append((day, lexer.keys(r["new_content"] or "", r["subject"] or "")))
        seq = int(rows[-1]["ingest_seq"])
        done += len(rows)
        pending += len(rows)
        if pending >= _FLUSH:
            flush()
        if progress:
            progress("count", done, todo)
    if pending:
        flush()


def _candidates(db, asof: str, axis_start: str, stop: frozenset) -> list[dict]:
    """조용해진 낱말 후보 — 나온 메일이 많은 순."""
    cut = (date.fromisoformat(asof) - timedelta(days=FADE_DAYS)).isoformat()
    out = []
    # 기간·밀도는 SQL 에서 먼저 거른다 — 상한(LIMIT)이 드문드문 쓰는 흔한 말로 차지 않게
    for r in db.execute(
            """SELECT term, first_on, last_on, total FROM word_life
               WHERE last_on <= ? AND last_on >= ? AND total >= ?
                 AND julianday(last_on) - julianday(first_on) >= ?
                 AND total * 7.0 >= ? * (julianday(last_on) - julianday(first_on))
               ORDER BY total DESC, term LIMIT ?""",
            (cut, axis_start, MIN_TOTAL, MIN_SPAN_DAYS, MIN_PER_WEEK, _CAND_LIMIT)):
        if not _word_ok(r["term"], stop):
            continue
        if not _dense(r["total"], r["first_on"], r["last_on"]):
            continue
        out.append({"term": r["term"], "first": r["first_on"], "last": r["last_on"],
                    "basis": f"{r['total']}:{r['last_on']}",
                    "gone": _day_gap(r["last_on"], asof)})
    return out


def _examine(store, cfg, cands: list[dict], today: str, stop: frozenset,
             progress, lexer: _Lexer, noise: _Noise) -> dict:
    """후보 낱말이 나온 메일을 **한 번에** 훑어 설명판 재료를 만든다.

    낱말마다 따로 본문을 뒤지면 후보 수만큼 전 기간을 읽는다. 한 번 읽으면서 부분
    문자열로 먼저 거르고(C 속도), 걸린 메일만 낱말로 쪼개 정말 그 낱말인지 확인한다 —
    `배터리` 는 `배터리팩` 안에도 들어 있지만 낱말로는 다른 말이다.
    """
    db = store.db
    keys = [c["term"] for c in cands]
    ko = [k for k in keys if not k[0].isascii()]
    en = [k for k in keys if k[0].isascii()]
    hits: dict[str, list] = {k: [] for k in keys}
    lo = min(c["first"] for c in cands)
    hi = (date.fromisoformat(max(c["last"] for c in cands))
          + timedelta(days=1)).isoformat()
    me = {a.lower() for a in (cfg.my_addresses or [])}
    todo = db.execute("SELECT COUNT(*) FROM messages WHERE sent_on >= ? AND sent_on < ?",
                      (lo, hi)).fetchone()[0]
    done = 0
    for r in db.execute(
            """SELECT id, thread_id, subject, sender_addr, to_addrs, sent_on,
                      is_sent, new_content
               FROM messages WHERE sent_on >= ? AND sent_on < ?
               ORDER BY sent_on, id""", (lo, hi)):
        done += 1
        if progress and done % _BATCH == 0:
            progress("pick", done, todo)
        subject, body = r["subject"] or "", r["new_content"] or ""
        text = subject + "\n" + body
        found = [k for k in ko if k in text]
        if en:
            low = text.lower()
            found += [k for k in en if k in low]
        if not found:
            continue
        day = (r["sent_on"] or "")[:10]
        if not _valid_day(day) or day > today:
            continue
        if noise(r["sender_addr"], subject, r["is_sent"]):
            continue
        present = lexer.keys(body, subject)         # 빠른 길로 한 번 더 거른다
        wanted = {k for k in found if k in present}
        if not wanted:
            continue
        head, main = lexer.split(body, subject)
        pairs: dict[str, set] = {}
        near: dict[str, dict] = {}
        low_subject = subject.lower()
        # 본문을 먼저 본다 — 표기는 본문의 것을 앞세운다. 제목은 정규화되며 소문자가
        # 되므로(`PoC`→`poc`) 제목에만 나온 영문 낱말은 원래 제목에서 글자를 되찾는다.
        for part, from_body in ((main, True), (head, False)):
            for sentence in part:
                for i, (key, shown) in enumerate(sentence):
                    if key not in wanted:
                        continue
                    around = [(key, shown)]
                    if i and sentence[i - 1][0] != key:
                        pairs.setdefault(key, set()).add((sentence[i - 1][0], key))
                        around.append(sentence[i - 1])
                    if i + 1 < len(sentence) and sentence[i + 1][0] != key:
                        pairs.setdefault(key, set()).add((key, sentence[i + 1][0]))
                        around.append(sentence[i + 1])
                    forms = near.setdefault(key, {})
                    for k2, shown2 in around:
                        if k2 in forms:
                            continue
                        if not from_body and k2[:1].isascii():
                            at = low_subject.find(k2)
                            if at >= 0:
                                shown2 = subject[at:at + len(k2)]
                        forms[k2] = shown2
        if not near:
            continue
        sender = (r["sender_addr"] or "").lower()
        if r["is_sent"] or sender in me:
            who = [a for a in (x.strip().lower() for x in (r["to_addrs"] or "").split(";"))
                   if a and a not in me]
        else:
            who = [sender] if sender else []
        for k, forms in near.items():
            hits[k].append((r["id"], r["thread_id"], day, who, pairs.get(k, set()), forms))
    totals: dict[str, int] = {}

    def total_of(term: str) -> int:
        if term not in totals:
            row = db.execute("SELECT total FROM word_life WHERE term=?", (term,)).fetchone()
            totals[term] = int(row[0]) if row else 0
        return totals[term]

    return {c["term"]: _detail(c["term"], hits[c["term"]], stop, total_of) for c in cands}


def _detail(term: str, mails: list, stop: frozenset, total_of) -> dict:
    """한 낱말의 설명판 재료. 걸지 않을 것은 {"skip": 이유}.

    total_of(낱말) 은 그 낱말이 나온 메일 수(센 기간 전체)다.
    """
    if len(mails) < MIN_TOTAL:
        return {"skip": "few"}
    # 두 낱말로 부를 것인가 — '클로저'가 나온 메일 대부분에서 '타이밍' 바로 뒤라면
    # 전시품의 이름은 '타이밍 클로저'다. 반쪽짜리 이름 둘이 따로 걸리는 것도 막는다.
    # 그런 짝이 여럿이면(앞에도 뒤에도 늘 같은 말이 붙는다) 서로만 붙어 다니는 쪽을
    # 고른다 — '클로저 상황'이 아니라 '타이밍 클로저'. '상황'은 다른 메일에도 흔하다.
    pair_n: Counter = Counter(p for m in mails for p in m[4])
    need = max(PHRASE_MIN, math.ceil(PHRASE_SHARE * len(mails)))

    def other(cand: tuple) -> str:
        return cand[0] if cand[1] == term else cand[1]

    close = [(n / max(n, total_of(other(cand))), n, cand)
             for cand, n in pair_n.items() if n >= need and _word_ok(other(cand), stop)]
    pair = max(close)[2] if close else None
    if pair:
        mails = [m for m in mails if pair in m[4]]
    parts = pair or (term,)
    shown = []
    for p in parts:
        forms: Counter = Counter(m[5][p] for m in mails if p in m[5])
        shown.append(sorted(forms.items(), key=lambda x: (-x[1], x[0]))[0][0]
                     if forms else p)
    if len(mails) < MIN_TOTAL:
        return {"skip": "few"}
    threads = {m[1] for m in mails}
    if len(threads) < MIN_THREADS:
        return {"skip": "one-thread"}
    mails.sort(key=lambda m: (m[2], m[0]))
    first, last = mails[0][2], mails[-1][2]
    if not _dense(len(mails), first, last):
        return {"skip": "sparse"}
    months: Counter = Counter(m[2][:7] for m in mails)
    peak_ym = sorted(months.items(), key=lambda x: (-x[1], x[0]))[0][0]
    who: Counter = Counter(a for m in mails for a in m[3])
    seen, peak_ids = set(), []
    for m in mails:                         # 전성기의 메일 — 스레드마다 첫 통부터
        if m[2][:7] == peak_ym and m[1] not in seen:
            seen.add(m[1])
            peak_ids.append(m[0])
    for m in mails:                         # 스레드가 적으면 같은 스레드의 뒤 통으로 채운다
        if m[2][:7] == peak_ym and m[0] not in peak_ids:
            peak_ids.append(m[0])
    return {
        "key": " ".join(parts), "name": " ".join(shown),
        "first": first, "last": last, "total": len(mails), "threads": len(threads),
        "months": dict(sorted(months.items())), "peak": peak_ym,
        "who": [a for a, _n in sorted(who.items(), key=lambda x: (-x[1], x[0]))[:WHO_MAX]],
        "last_ids": [m[0] for m in reversed(mails[-LAST_KEEP:])],
        "peak_ids": peak_ids[:PEAK_KEEP],
        "ids": [m[0] for m in mails],       # 같은 이야기 묶기(_stories)에 쓴다
    }


def _examined(db, asof: str, axis_start: str, stop: frozenset,
              stop_names: frozenset) -> list[dict]:
    """살펴본 낱말 가운데 지금도 걸 수 있는 설명판 재료 — 나온 메일이 많은 순.

    낱말 행이 바뀐 것(다시 나왔다 — basis 불일치)과 축 밖으로 나간 것은 빠진다.
    이름·불용어는 살펴본 뒤에도 바뀌므로 읽을 때마다 다시 건다.
    """
    cut = (date.fromisoformat(asof) - timedelta(days=FADE_DAYS)).isoformat()
    by_key: dict[str, dict] = {}
    for r in db.execute(
            """SELECT e.detail FROM word_exhibits e
               JOIN word_life l ON l.term = e.term
               WHERE (l.total || ':' || l.last_on) = e.basis
                 AND l.last_on <= ? AND l.last_on >= ?""", (cut, axis_start)):
        try:
            d = json.loads(r["detail"])
        except ValueError:
            continue
        if not isinstance(d, dict) or "skip" in d or not d.get("key"):
            continue
        if not all(_word_ok(part, stop) for part in d["key"].split(" ")):
            continue
        if d["key"].lower() in stop_names or str(d.get("name", "")).lower() in stop_names:
            continue
        d["gone"] = _day_gap(d["last"], asof)
        old = by_key.get(d["key"])          # 두 낱말이 같은 이름으로 모였으면 하나만 건다
        if old is None or d["total"] > old["total"]:
            by_key[d["key"]] = d
    return sorted(by_key.values(), key=lambda d: (-d["total"], d["key"]))


def _stories(items: list[dict]) -> list[dict]:
    """같은 메일에서 함께 살다 간 낱말을 한 이야기로 묶는다.

    끝난 과제 하나는 낱말 여럿을 데리고 사라진다. 그대로 걸면 같은 과제가 전시실을
    덮으므로, 나온 메일이 절반 넘게 겹치는(자카드 KIN_SHARE) 낱말은 나온 메일이 가장
    많은 낱말 밑에 이름만 곁들인다. 겹침이 그보다 작으면 같은 과제의 말이라도 따로 건다 —
    과제 이름 하나가 그 시절의 낱말을 모두 삼키지 않게 하려는 것이다.
    """
    reps: list[dict] = []
    for d in items:                         # 나온 메일이 많은 순
        ids = set(d.get("ids") or ())
        best, share = None, 0.0
        for r in reps:
            both = len(ids & r["_ids"])
            if both:
                j = both / (len(ids) + len(r["_ids"]) - both)
                if j > share:
                    best, share = r, j
        if best is not None and share >= KIN_SHARE:
            best["kin"].append(d["name"])
            continue
        d["_ids"], d["kin"] = ids, []
        reps.append(d)
    return reps


def _curate(store, cfg, asof: str, axis_start: str, today: str, progress,
            lexer: _Lexer, noise: _Noise) -> None:
    """전시 목록을 맞춘다 — 아직 살펴보지 않은 후보만 본문을 읽는다.

    전시품은 **더는 안 나오는 낱말**이라 한 번 만든 설명판은 새 메일이 와도 그대로다.
    낱말 행이 바뀌었을 때(다시 나왔다 — basis 불일치)만 버린다. 살펴본 후보가 걸리지
    않거나(스레드 하나뿐) 다른 낱말 밑으로 들어가면 자리가 비므로, 전시실이 찰 때까지
    다음 후보로 되풀이한다(_ROUNDS).
    """
    db = store.db
    stop, stop_names = _stop(store, cfg)
    cands = _candidates(db, asof, axis_start, stop)
    for _round in range(_ROUNDS):
        seen = {r["term"]: r["basis"] for r in db.execute(
            "SELECT term, basis FROM word_exhibits")}
        reps = _stories(_examined(db, asof, axis_start, stop, stop_names))
        n_gone = sum(1 for d in reps if d["gone"] >= GONE_DAYS)
        n_fade = len(reps) - n_gone
        pending = []
        for c in cands:
            if seen.get(c["term"]) == c["basis"]:
                continue                    # 이미 살펴봤다(걸렸든 안 걸렸든)
            if c["gone"] >= GONE_DAYS:
                if n_gone >= HALL_ROWS:
                    continue
                n_gone += 1                 # 살펴보면 걸릴 것으로 보고 자리를 잡아 둔다
            else:
                if n_fade >= FADING_ROWS:
                    continue
                n_fade += 1
            pending.append(c)
            if len(pending) >= _ROUND_CAP:
                break
        if not pending:
            break
        if progress:
            progress("pick", 0, 0)
        found = _examine(store, cfg, pending, today, stop, progress, lexer, noise)
        db.executemany(
            "INSERT OR REPLACE INTO word_exhibits(term, basis, detail) VALUES (?, ?, ?)",
            [(c["term"], c["basis"],
              json.dumps(found[c["term"]], ensure_ascii=False, separators=(",", ":")))
             for c in pending])
        db.commit()
    db.execute(
        """DELETE FROM word_exhibits WHERE NOT EXISTS (
             SELECT 1 FROM word_life l
             WHERE l.term = word_exhibits.term
               AND (l.total || ':' || l.last_on) = word_exhibits.basis)""")


def refresh(store, cfg, today: str, progress=None) -> dict:
    """새 메일을 낱말 집계에 더하고 전시 목록을 맞춘다 — **쓰는 곳은 여기 하나.**

    요청 스레드에서 부르지 않는다(web 의 박물관 잡이 자기 `Store` 로 부른다).
    돌려주는 값은 저장한 상태(메일이 없으면 빈 dict).
    """
    db = store.db
    asof = _asof(db, today)
    if not asof:
        return {}
    db.executescript(_DDL)
    fp, max_seq = _fingerprint(cfg), _max_seq(db)
    st = _state(db)
    if (not st or st.get("v") != VERSION or st.get("fp") != fp
            or max_seq < int(st.get("seq", 0))):
        # 규칙·노이즈 설정이 바뀌었거나 메일함이 갈렸다 — 더해 가던 집계를 믿을 수 없다
        db.execute("DELETE FROM word_life")
        db.execute("DELETE FROM word_exhibits")
        st = {"v": VERSION, "fp": fp, "seq": 0, "upto": 0, "mails": 0, "first": "",
              "since": _ym_add(asof[:7], -(AXIS_MONTHS - 1)) + "-01",
              "asof": "", "done": False}
        _save_state(db, st)
        db.commit()
    lexer, noise = _Lexer(), _Noise(cfg)
    _count_new(store, st, today, progress, lexer, noise)
    _curate(store, cfg, asof, _axis(asof, st.get("first") or asof)[0] + "-01",
            today, progress, lexer, noise)
    st.update(asof=asof, done=True, upto=int(st["seq"]))
    _save_state(db, st)
    db.commit()
    return st


# ------------------------------------------------------------------ 읽기(화면 재료)

def _axis(asof: str, first: str) -> list[str]:
    """띠를 그릴 달 목록 — 마지막 메일의 달에서 거슬러 최대 AXIS_MONTHS."""
    end = asof[:7]
    span = _ym_gap(first[:7], end) + 1 if first else AXIS_MONTHS
    n = max(MIN_AXIS_MONTHS, min(AXIS_MONTHS, span))
    return [_ym_add(end, i - (n - 1)) for i in range(n)]


def load(store, cfg, today: str) -> dict:
    """저장된 집계에서 화면 재료를 읽는다 — **쓰지 않는다.**

    ready=False 면 아직 한 번도 세지 않은 것이다. 전시품의 '며칠째'는 저장할 때의
    기준일(asof)로 잰다 — 고른 기준과 보이는 숫자가 어긋나지 않게.
    """
    db = store.db
    st = _built(db)
    if st is None:
        return {"ready": False, "exhibits": [], "fading": [], "mails": 0}
    asof = st["asof"]
    months = _axis(asof, st.get("first") or asof)
    stop, stop_names = _stop(store, cfg)
    items = []
    for d in _stories(_examined(db, asof, months[0] + "-01", stop, stop_names)):
        counts = [int(d["months"].get(ym, 0)) for ym in months]
        if not any(counts):
            continue
        # 그림은 축 안의 값(top)으로, 사실(전성기·나온 메일)은 센 기간 전체로 말한다 —
        # 센 기간은 처음 센 달에 고정이라 시간이 지나면 축(최근 18개월)보다 길어진다.
        d["counts"] = counts
        d["top"] = max(counts)
        d["top_ym"] = months[counts.index(d["top"])]
        peak = d.get("peak")
        if peak not in d["months"]:
            peak = sorted(d["months"].items(), key=lambda x: (-int(x[1]), x[0]))[0][0]
        d["peak_ym"], d["peak_n"] = peak, int(d["months"][peak])
        items.append(d)
    exhibits = [d for d in items if d["gone"] >= GONE_DAYS][:HALL_ROWS]
    for no, d in enumerate(exhibits, 1):
        d["no"] = no
    fading = sorted((d for d in items if FADE_DAYS <= d["gone"] < GONE_DAYS),
                    key=lambda d: (-d["gone"], -d["total"], d["key"]))[:FADING_ROWS]
    return {"ready": True, "asof": asof, "months": months, "exhibits": exhibits,
            "fading": fading, "mails": int(st.get("mails", 0)),
            "first": st.get("first") or "", "stale": not is_current(store, cfg, today)}


def _mails(store, ids: list[int]) -> dict[int, dict]:
    """번호 → 메일 머리글. 집계에는 번호만 두고 제목은 그릴 때 읽는다(원문을 복제하지
    않는다). 숨긴 스레드의 메일은 **돌려주지 않는다** — 숨김은 목록에서 조용히 하라는 뜻이다."""
    ids = [int(i) for i in ids]
    if not ids:
        return {}
    hidden = store.hidden_thread_ids()
    marks = ",".join("?" * len(ids))
    out = {}
    for r in store.db.execute(
            f"""SELECT id, thread_id, subject, sender_name, sender_addr, sent_on, is_sent
                FROM messages WHERE id IN ({marks})""", ids):
        if r["thread_id"] not in hidden:
            out[r["id"]] = dict(r)
    return out


def _people(store, addrs: list[str]) -> dict[str, str]:
    addrs = [a for a in addrs if a]
    if not addrs:
        return {}
    marks = ",".join("?" * len(addrs))
    return {r["addr"].lower(): r["name"] for r in store.db.execute(
        f"SELECT addr, name FROM people WHERE addr IN ({marks})", addrs) if r["name"]}


# ------------------------------------------------------------------ 그리기

def _esc(s) -> str:
    return html.escape(str(s), quote=True)


def _pos(day: str, months: list[str]) -> float:
    """날짜 → 달 눈금 위의 위치(0 … 달 수). 달 안에서는 일수만큼 나아간다."""
    i = _ym_gap(months[0], day[:7])
    if i < 0:
        return 0.0
    if i >= len(months):
        return float(len(months))
    dim = calendar.monthrange(int(day[:4]), int(day[5:7]))[1]
    return i + int(day[8:10]) / dim


def _spindle(pts: list[tuple[float, float]], cy: float) -> str:
    """방추 꼴 — 가운데 선(cy)을 기준으로 위아래로 부풀었다가 끝난다.
    pts: [(x, 반높이)…]. 캣멀-롬을 베지어로 바꾸고 0 아래로 넘지 않게 자른다."""
    segs = []
    n = len(pts)
    for i in range(n - 1):
        p0, p1, p2, p3 = pts[max(0, i - 1)], pts[i], pts[i + 1], pts[min(n - 1, i + 2)]
        c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6]
        c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6]
        c1[0], c2[0] = min(c1[0], p2[0]), max(c2[0], p1[0])
        c1[1], c2[1] = max(0.0, c1[1]), max(0.0, c2[1])
        segs.append((p1, c1, c2, p2))
    out = [f"M{pts[0][0]:.1f},{cy - pts[0][1]:.1f}"]
    for _p1, c1, c2, p2 in segs:
        out.append(f"C{c1[0]:.1f},{cy - c1[1]:.1f} {c2[0]:.1f},{cy - c2[1]:.1f} "
                   f"{p2[0]:.1f},{cy - p2[1]:.1f}")
    out.append(f"L{pts[-1][0]:.1f},{cy + pts[-1][1]:.1f}")
    for p1, c1, c2, _p2 in reversed(segs):
        out.append(f"C{c2[0]:.1f},{cy + c2[1]:.1f} {c1[0]:.1f},{cy + c1[1]:.1f} "
                   f"{p1[0]:.1f},{cy + p1[1]:.1f}")
    return "".join(out) + "Z"


def _life_path(d: dict, months: list[str], width: float, cy: float,
               hmax: float, vmax: int) -> tuple[str, float, float, float]:
    """한 낱말의 띠 — (경로, 마지막 날의 x, 가장 굵은 곳의 x, 그곳의 반높이).
    축보다 먼저 시작한 낱말은 왼쪽 끝에서 잘린 채로 시작한다."""
    nm = len(months)
    counts = d["counts"]
    first_i = next(i for i, c in enumerate(counts) if c)
    last_pos = max(_pos(d["last"], months), first_i + 0.05)
    last_i = min(nm - 1, int(last_pos - 1e-9))

    def x(p: float) -> float:
        return p / nm * width

    def half(c: int) -> float:
        return max(1.2, hmax * math.sqrt(c / vmax)) if c > 0 else 0.0

    clipped = d["first"][:7] < months[0]
    pts = [(x(first_i), half(counts[first_i]) if clipped else 0.0)]
    peak_x = x(first_i + 0.5)
    for i in range(first_i, last_i + 1):
        cx = x(i + 0.5) if i < last_i else x((i + last_pos) / 2)
        pts.append((cx, half(counts[i])))
        if months[i] == d["top_ym"]:
            peak_x = cx
    pts.append((x(last_pos), 0.0))
    return _spindle(pts, cy), x(last_pos), peak_x, half(d["top"])


def _href(key: str = "", gone: int = GONE_DAYS, sort: str = "recent") -> str:
    q = []
    if gone != GONE_DAYS:
        q.append(f"gone={gone}")
    if sort != "recent":
        q.append(f"sort={sort}")
    if key:
        q.append("w=" + urllib.parse.quote(key))
    return "/stats/museum" + ("?" + "&".join(q) if q else "")


def _mail_link(m: dict, people: dict, me: set) -> str:
    sender = (m["sender_addr"] or "").lower()
    who = ("내가 보냄" if m["is_sent"] or sender in me
           else people.get(sender) or m["sender_name"] or sender)
    return (f"<a class='mz-mail' href='/thread/{m['thread_id']}#msg-{m['id']}'>"
            f"<span class='sj'>{_esc(m['subject'] or '(제목 없음)')}</span>"
            f"<span class='mt'>{_esc(who)} · {_dot((m['sent_on'] or '')[:10])}</span></a>")


def _placard(store, cfg, d: dict, months: list[str]) -> str:
    """설명판 — 고른 낱말 하나의 생애."""
    me = {a.lower() for a in (cfg.my_addresses or [])}
    mails = _mails(store, d["last_ids"] + d["peak_ids"])
    people = _people(store, d["who"] + [m["sender_addr"].lower() for m in mails.values()
                                        if m["sender_addr"]])
    bars = []
    last_i = max(i for i, c in enumerate(d["counts"]) if c)
    for i, c in enumerate(d["counts"]):
        tip = f"{months[i].replace('-', '.')} · {c}통"
        if c:
            h = max(2, round(66 * c / d["top"]))
            pk = months[i] == d["top_ym"]
            bars.append(f"<span class='{'pk' if pk else ''}' title='{tip}'>"
                        + (f"<em>{c}통</em>" if pk else "")
                        + f"<i style='height:{h}px'></i></span>")
        else:
            bars.append(f"<span class='{'z' if i > last_i else ''}' title='{tip}'>"
                        "<i></i></span>")
    span = _ym_gap(d["first"][:7], d["last"][:7]) + 1
    who = "".join(f"<span>{_esc(people.get(a) or a.split('@')[0])}</span>"
                  for a in d["who"])
    last = [mails[i] for i in d["last_ids"] if i in mails][:1]
    peak = [mails[i] for i in d["peak_ids"] if i in mails][:PEAK_SHOW]
    out = [
        f"<div class='no'>전시품 {d['no']:02d}</div>" if d.get("no") else
        "<div class='no'>조용해지는 중</div>",
        f"<h3>{_esc(d['name'])}</h3>",
        f"<p class='verdict'><b>{d['gone']}일째</b> 어느 메일에도 나오지 않았습니다.</p>",
        "<div class='mz-bars' role='img' aria-label='달마다 이 낱말이 나온 메일 수'>"
        + "".join(bars) + "</div>",
        f"<div class='mz-barax'><span>{months[0].replace('-', '.')}</span>"
        f"<span>{months[-1].replace('-', '.')}</span></div>",
        "<dl class='mz-facts'>",
        f"<div><dt>활동 기간</dt><dd>{d['first'][:7].replace('-', '.')} – "
        f"{d['last'][:7].replace('-', '.')}<small>{span}개월</small></dd></div>",
        f"<div><dt>전성기</dt><dd>한 달 {d['peak_n']}통"
        f"<small>{d['peak_ym'].replace('-', '.')}</small></dd></div>",
        f"<div><dt>마지막 출현</dt><dd>{_dot(d['last'])}"
        f"<small>{d['gone']}일 전</small></dd></div>",
        f"<div><dt>나온 메일</dt><dd>{d['total']}통"
        f"<small>스레드 {d['threads']}개</small></dd></div>",
        "</dl>",
    ]
    if d.get("kin"):
        more = len(d["kin"]) - KIN_SHOW
        out.append("<div class='mz-h'>함께 사라진 말</div><div class='mz-who kin'>"
                   + "".join(f"<span>{_esc(k)}</span>" for k in d["kin"][:KIN_SHOW])
                   + (f"<span class='more'>외 {more}개</span>" if more > 0 else "")
                   + "</div>")
    if who:
        out.append(f"<div class='mz-h'>함께 자주 나온 사람</div><div class='mz-who'>{who}</div>")
    if last:
        out.append("<div class='mz-h'>마지막으로 나온 메일</div>"
                   + _mail_link(last[0], people, me))
    if peak:
        out.append(f"<div class='mz-h'>전성기의 메일 — {d['peak_ym'].replace('-', '.')}</div>"
                   + "".join(_mail_link(m, people, me) for m in peak))
    q = urllib.parse.quote(d["name"])
    out.append(f"<div class='mz-act'><a class='mz-btn ghost' href='/search?q={q}'>"
               "이 낱말로 메일 찾기</a></div>")
    return "".join(out)


def _hall(rows: list[dict], sel: dict | None, months: list[str], asof: str,
          today: str, gone: int, sort: str) -> str:
    """수명 띠 — 낱말마다 한 줄. 띠의 굵기가 그 달의 메일 수, 끝이 마지막으로 나온 날."""
    nm = len(months)
    vmax = max(d["top"] for d in rows)
    now_pct = _pos(asof, months) / nm * 100
    lines, labels = [], []
    for i, ym in enumerate(months):
        mo = int(ym[5:7])
        if (mo - 1) % 3:
            continue
        pct = i / nm * 100
        tone = "var(--base)" if mo == 1 else "var(--grid)"
        lines.append(f"linear-gradient({tone},{tone}) {pct:.2f}% 0/1px 100% no-repeat")
        labels.append(f"<span style='left:{pct:.2f}%'>{mo}월</span>")
        if mo == 1 or i == 0:
            labels.append(f"<span class='yr' style='left:{pct:.2f}%'>{ym[:4]}</span>")
    if months[0][5:7] not in ("01", "04", "07", "10"):
        labels.append(f"<span class='yr' style='left:0%'>{months[0][:4]}</span>")
    lines.append(f"linear-gradient(var(--ink-3),var(--ink-3)) {now_pct:.2f}% 0/1px 100% no-repeat")
    now = "오늘" if asof == today else f"{int(asof[5:7])}/{int(asof[8:10])}"
    labels.append(f"<span class='now' style='left:{now_pct:.2f}%'>{now}</span>")
    out = [f"<div class='mz-rows' style=\"--mz-lines:{','.join(lines)}\">",
           "<div class='mz-axis'><span></span><span class='ax'>" + "".join(labels)
           + "</span><span></span></div>"]
    for d in rows:
        path, last_x, peak_x, peak_h = _life_path(d, months, 1000, 20, 17, vmax)
        on = sel is not None and d["key"] == sel["key"]
        out.append(
            f"<a class='mz-row{' sel' if on else ''}' data-mz href='{_esc(_href(d['key'], gone, sort))}'"
            f" aria-label='{_esc(d['name'])} — 마지막 출현 {d['gone']}일 전'"
            + (" aria-current='true'" if on else "") + ">"
            f"<span class='wl'><b>{_esc(d['name'])}</b>"
            f"<small>한때 한 달 {d['peak_n']}통</small></span>"
            "<span class='ch'>"
            f"<i class='tail' style='left:{last_x / 10:.2f}%;right:{100 - now_pct:.2f}%'></i>"
            "<svg viewBox='0 0 1000 40' preserveAspectRatio='none' aria-hidden='true'>"
            f"<path d='{path}'/></svg>"
            f"<i class='cap' style='left:{last_x / 10:.2f}%'></i>"
            + (f"<em class='pk' style='left:{peak_x / 10:.2f}%;top:{9 - peak_h:.0f}px'>"
               f"{d['top']}통</em>" if on else "")
            + f"</span><span class='ago'>{d['gone']}일 전</span></a>")
    out.append("</div>")
    return "".join(out)


def _mini(counts: list[int], w: int, h: int) -> str:
    vmax = max(counts) or 1
    pts = [(0.0, 0.0)]
    for i, c in enumerate(counts):
        pts.append(((i + 0.5) / len(counts) * w,
                    max(1.0, (h / 2 - 1) * math.sqrt(c / vmax)) if c else 0.0))
    pts.append((float(w), 0.0))
    return (f"<svg viewBox='0 0 {w} {h}' aria-hidden='true'>"
            f"<path d='{_spindle(pts, h / 2)}'/></svg>")


def _fading(store, cfg, rows: list[dict], months: list[str]) -> str:
    me = {a.lower() for a in (cfg.my_addresses or [])}
    mails = _mails(store, [i for d in rows for i in d["last_ids"]])
    people = _people(store, [m["sender_addr"].lower() for m in mails.values()
                             if m["sender_addr"]])
    out = ["<div class='mz-fade'><div class='fr hd'><div>낱말</div><div>최근 6개월</div>"
           "<div>조용한 기간</div><div>마지막으로 나온 메일</div></div>"]
    for d in rows:
        last = [mails[i] for i in d["last_ids"] if i in mails][:1]
        if last:
            m = last[0]
            sender = (m["sender_addr"] or "").lower()
            who = ("내가 보냄" if m["is_sent"] or sender in me
                   else people.get(sender) or m["sender_name"] or sender)
            cell = (f"<a class='lm' href='/thread/{m['thread_id']}#msg-{m['id']}'>"
                    f"{_esc(m['subject'] or '(제목 없음)')}"
                    f"<small>{_esc(who)} · {_dot(d['last'])}</small></a>")
        else:
            cell = f"<span class='lm none'>{_dot(d['last'])}</span>"
        left = GONE_DAYS - d["gone"]
        out.append(
            f"<div class='fr'><div><span class='fw'>{_esc(d['name'])}</span></div>"
            f"<div>{_mini(d['counts'][-6:], 110, 26)}</div>"
            f"<div class='q'><b>{d['gone']}일째</b> 조용 · 전시까지 {left}일"
            f"<div class='meter'><i style='width:{round(d['gone'] / GONE_DAYS * 100)}%'></i>"
            f"</div></div><div class='lmc'>{cell}</div></div>")
    out.append("</div>")
    return "".join(out)


_RULES = (
    f"전시 기준 — 메일 {MIN_TOTAL}통 이상, {MIN_SPAN_DAYS // 7}주 넘게, 평균 주 1통 넘게, "
    f"스레드 {MIN_THREADS}개 이상에서 쓰이다가 {GONE_DAYS}일 넘게 안 나온 낱말입니다. 나온 "
    f"메일이 많은 순으로 {HALL_ROWS}점까지 걸고, 같은 메일에 함께 나온 낱말은 한 줄로 묶습니다. "
    "자동 발송 메일은 세지 않고, 사람 이름·서술어·숫자가 절반을 넘는 영문 낱말(판 번호·"
    "일련번호)은 뺍니다. 조사와 어미만 벗긴 낱말이라 같은 말의 다른 꼴이 따로 걸릴 수 "
    "있고, 해마다 돌아오는 말은 다시 나오면 내려갑니다. 걸고 싶지 않은 낱말은 "
    "<code>config.toml</code> 의 <code>[museum] stop = [\"낱말\"]</code> 에 적습니다.")


def _wait(job: dict) -> str:
    done, total = int(job.get("done") or 0), int(job.get("total") or 0)
    if job.get("stage") == "pick":
        line = ("전시품을 고르는 중입니다" + (f" — {done:,} / {total:,}통" if total else "."))
        pct = min(100, round(done / total * 100)) if total else 100
    elif total:
        line = f"메일의 낱말을 세는 중입니다 — {done:,} / {total:,}통"
        pct = min(100, round(done / total * 100))
    else:
        line, pct = "메일의 낱말을 세는 중입니다.", 0
    return ("<section class='card mz-wait'><div data-museum-running='1' hidden></div>"
            f"<p>{line}</p><div class='meter'><i style='width:{pct}%'></i></div>"
            "<p class='desc'>전 기간을 세는 것은 처음 한 번뿐입니다(앱을 켜면 배경에서 미리 "
            "세어 둡니다). 다음부터는 새로 온 메일만 더합니다. 이 화면은 끝나면 스스로 "
            "바뀝니다.</p></section>")


def render(store, cfg, today: str, sel: str = "", gone: int = GONE_DAYS,
           sort: str = "recent", job: dict | None = None) -> str:
    """박물관 본문(`#mz-root`). 읽기만 한다 — 집계가 없거나 뒤처졌으면 그렇다고 말한다."""
    job = job or {}
    gone = gone if gone in GONE_CHOICES else GONE_DAYS
    sort = sort if sort in ("recent", "peak") else "recent"
    back = "<a class='replay' href='/stats'>← 통계로</a>"

    def page(meta: str, body: str) -> str:
        return ("<div id='mz-root'><header class='hero'><h1>사라진 단어 박물관</h1>"
                f"<div class='meta'>{meta}</div>{back}</header>{body}</div>")

    lead = "한때 자주 쓰다가 오래 나오지 않은 낱말"
    if not _asof(store.db, today):
        return page(lead, "<p class='empty'>메일이 없습니다 — 먼저 동기화하세요.</p>")
    data = load(store, cfg, today)
    if not data["ready"]:
        if job.get("error") and not job.get("running"):
            return page(lead, "<section class='card'><p class='empty'>낱말을 세지 못했습니다 — "
                        f"{_esc(job['error'])}</p><a class='mz-more' href='/stats/museum'>"
                        "다시 시도</a></section>")
        return page(lead, _wait(job))
    months, asof = data["months"], data["asof"]
    period = (f"{_dot(data['first'] or asof)[:7]} – {_dot(asof)[:7]}"
              f" 메일 {data['mails']:,}통 기준")
    meta = f"{lead} · 전시품 <b>{len(data['exhibits'])}</b>점 · {period}"
    if asof != today:
        meta += f" · 마지막 메일({_dot(asof)})을 오늘로 봅니다"
    notes = []
    if job.get("running"):
        notes.append("<div class='note'><span data-museum-running='1' hidden></span>"
                     "새로 온 메일을 반영하는 중입니다 — 끝나면 화면이 바뀝니다.</div>")
    elif job.get("error") and data["stale"]:
        notes.append("<div class='note'>새로 온 메일을 반영하지 못했습니다 — "
                     f"{_esc(job['error'])}. 아래는 이전 집계입니다.</div>")
    ex = data["exhibits"]
    rows = [d for d in ex if d["gone"] >= gone]
    rows.sort(key=(lambda d: (d["gone"], d["no"])) if sort == "recent"
              else (lambda d: (-d["peak_n"], d["no"])))
    picked = next((d for d in rows if d["key"] == sel), rows[0] if rows else None)
    # 조건을 바꿔도 고른 낱말은 따라간다(그 조건에 남아 있으면 그대로, 없으면 첫 줄)
    keep = picked["key"] if picked is not None and picked["key"] == sel else ""
    chips = ["<div class='mz-bar' role='group' aria-label='전시 조건'>"
             "<span class='lbl'>조용한 기간</span>"]
    for v in GONE_CHOICES:
        label = "1년 넘게" if v == 365 else f"{v}일 넘게"
        n = sum(1 for d in ex if d["gone"] >= v)
        chips.append(f"<a class='mz-chip{' on' if v == gone else ''}' data-mz "
                     f"href='{_esc(_href(keep, v, sort))}'>{label}<b>{n}</b></a>")
    chips.append("<span class='sep'></span><span class='lbl'>순서</span>")
    for v, label in (("recent", "최근에 사라진 순"), ("peak", "전성기가 컸던 순")):
        chips.append(f"<a class='mz-chip{' on' if v == sort else ''}' data-mz "
                     f"href='{_esc(_href(keep, gone, v))}'>{label}</a>")
    chips.append("</div>")
    body = notes + (chips if ex else [])
    if picked is not None:
        body.append(
            "<div class='mz-grid'><section class='card mz-hall'>"
            "<h2><span class='no'>1</span>언제 살았고 언제 사라졌나 "
            f"<span class='win'>최근 {len(months)}개월</span></h2>"
            "<p class='desc'>띠가 두꺼울수록 그 달에 많이 나왔습니다. 띠가 끝난 곳이 "
            "마지막으로 나온 날입니다.</p>"
            + _hall(rows, picked, months, asof, today, gone, sort)
            + "<p class='mz-foot'>낱말을 누르면 설명판이 바뀝니다. AI 를 부르지 않고 "
              "메일 제목과 본문의 낱말 집계만 씁니다.</p></section>"
            "<section class='card mz-placard' id='mz-placard' aria-live='polite'>"
            + _placard(store, cfg, picked, months) + "</section></div>")
    elif ex:
        body.append("<section class='card'><p class='empty'>이 조건에 맞는 전시품이 "
                    "없습니다.</p></section>")
    else:
        body.append(
            "<section class='card'><p class='empty'>아직 전시품이 없습니다 — "
            f"자주 쓰던 낱말이 {GONE_DAYS}일 넘게 안 나오면 여기에 걸립니다. 메일이 "
            "몇 달치 쌓여야 볼 것이 생깁니다.</p></section>")
    if data["fading"]:
        body.append(
            f"<section class='card'><h2><span class='no'>2</span>조용해지는 중 "
            f"<span class='win'>{FADE_DAYS}~{GONE_DAYS - 1}일째</span></h2>"
            "<p class='desc'>아직 전시품은 아닙니다. 끝난 일이면 그대로 두면 되고, 잊은 "
            "일이면 지금 다시 꺼낼 수 있습니다.</p>"
            + _fading(store, cfg, data["fading"], months) + "</section>")
    body.append(f"<div class='note'>{_RULES}</div>")
    return page(meta, "".join(body))


def entry_card(store, cfg, today: str, counting: bool = False) -> str:
    """통계 화면 맨 아래의 입구 — 가장 최근에 사라진 낱말 셋. 읽기만 한다.

    아직 다 세지 않았으면 낱말 없이 문만 둔다. counting 은 지금 배경에서 세는 중인지다
    (세기를 깨우는 것은 web 쪽이다 — 여기는 그리기만 한다)."""
    if not _asof(store.db, today):
        return ""
    head = ("<section class='card'><h2><span class='no'>6</span>사라진 단어 "
            "<span class='win'>최근 {n}개월</span></h2>"
            f"<p class='desc'>한때 자주 쓰다가 {GONE_DAYS}일 넘게 나오지 않은 낱말 — "
            "끝난 과제와 잊은 주제가 여기 남습니다.</p>")
    data = load(store, cfg, today)
    if not data["ready"]:
        note = ("지금 배경에서 메일의 낱말을 세고 있습니다 — 끝나면 여기에 낱말이 걸립니다."
                if counting else
                "처음 한 번은 메일의 낱말을 셉니다(메일이 많으면 수십 초).")
        return (head.format(n=AXIS_MONTHS)
                + "<a class='mz-more' href='/stats/museum'>박물관 열기 →</a>"
                f"<p class='mz-foot'>{note} AI 는 부르지 않습니다.</p></section>")
    months, ex = data["months"], data["exhibits"]
    if not ex:
        return (head.format(n=len(months))
                + "<p class='empty'>아직 전시품이 없습니다.</p>"
                "<a class='mz-more' href='/stats/museum'>박물관 열기 →</a></section>")
    now_pct = _pos(data["asof"], months) / len(months) * 100
    cards = []
    for d in sorted(ex, key=lambda d: (d["gone"], d["no"]))[:3]:
        path, last_x, _x, _h = _life_path(d, months, 300, 15, 13, d["top"])
        cards.append(
            f"<a href='{_esc(_href(d['key']))}'><div class='ew'>{_esc(d['name'])}</div>"
            "<span class='es'>"
            f"<i class='tail' style='left:{last_x / 3:.2f}%;right:{100 - now_pct:.2f}%'></i>"
            "<svg viewBox='0 0 300 30' preserveAspectRatio='none' aria-hidden='true'>"
            f"<path d='{path}'/></svg></span>"
            f"<div class='em'><b>{d['gone']}일 전</b>에 마지막 · 한때 한 달 {d['peak_n']}통"
            "</div></a>")
    return (head.format(n=len(months)) + "<div class='mz-entry'>" + "".join(cards) + "</div>"
            f"<a class='mz-more' href='/stats/museum'>박물관에서 전시품 {len(ex)}점 모두 보기 →</a>"
            "</section>")


# ------------------------------------------------------------------ 자산
# CSS 는 raw 문자열이 아니다 — 백슬래시를 쓰지 않는다(CLAUDE.md 의 8진수 함정).

CSS = """
.mz-bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:0 0 16px}
.mz-bar .lbl{font-size:12.5px;color:var(--muted);margin-right:2px}
.mz-bar .sep{width:1px;height:18px;background:var(--border-2);margin:0 8px}
.mz-chip{font-size:13px;font-weight:600;color:var(--ink2);text-decoration:none;
  background:var(--surface);border:1px solid var(--border-2);border-radius:999px;
  padding:5px 12px}
.mz-chip b{font-weight:600;color:var(--muted);margin-left:5px}
.mz-chip:hover{background:var(--hover-bg)}
.mz-chip.on{background:var(--brand);border-color:var(--brand);color:var(--accent-fg)}
.mz-chip.on b{color:var(--accent-fg);opacity:.75}
.mz-grid{display:grid;grid-template-columns:minmax(0,1.75fr) minmax(310px,1fr);
  gap:18px;align-items:start;margin-bottom:18px}
.mz-grid section.card{margin-bottom:0}
@media (max-width:980px){.mz-grid{grid-template-columns:1fr}}
.mz-hall .desc{margin-bottom:6px}
.mz-rows{--mz-l:150px;--mz-r:72px;margin-top:6px}
.mz-axis,.mz-row{display:grid;align-items:center;
  grid-template-columns:var(--mz-l) minmax(0,1fr) var(--mz-r)}
.mz-axis{height:36px}
.mz-axis .ax{position:relative;height:100%}
.mz-axis .ax span{position:absolute;bottom:5px;font-size:11px;color:var(--muted);
  padding-left:4px;white-space:nowrap}
.mz-axis .ax span.yr{bottom:19px;font-weight:700;color:var(--ink-3)}
.mz-axis .ax span.now{bottom:19px;font-weight:700;color:var(--ink-3);padding-left:0;
  transform:translateX(-50%)}
.mz-row{position:relative;height:46px;border-radius:8px;text-decoration:none;
  color:inherit}
.mz-row:hover{background:var(--surface-2)}
.mz-row.sel{background:var(--sel-bg)}
.mz-row.sel::before{content:"";position:absolute;left:0;top:9px;bottom:9px;width:3px;
  border-radius:2px;background:var(--brand)}
.mz-row:focus-visible{outline:1.5px solid var(--brand);outline-offset:-1.5px}
.mz-row .wl{padding-left:12px;min-width:0}
.mz-row .wl b{display:block;font-size:13.5px;font-weight:600;color:var(--ink);
  overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.mz-row .wl small{display:block;font-size:11px;color:var(--muted)}
.mz-row .ch{position:relative;align-self:stretch;background:var(--mz-lines)}
.mz-row .ch svg{position:absolute;left:0;top:3px;width:100%;height:40px;display:block}
.mz-row .ch path{fill:var(--base)}
.mz-row:hover .ch path{fill:var(--ink-3)}
.mz-row.sel .ch path{fill:var(--brand)}
.mz-row .tail,.mz-entry .tail{position:absolute;top:50%;height:0;
  border-top:1.5px dotted var(--base)}
.mz-row .cap{position:absolute;top:50%;width:7px;height:7px;margin:-3.5px 0 0 -3.5px;
  border-radius:50%;background:var(--surface);border:1.4px solid var(--ink-3);
  box-sizing:border-box}
.mz-row.sel .cap{border-color:var(--brand)}
.mz-row .pk{position:absolute;font-size:11px;font-weight:700;font-style:normal;
  color:var(--brand);transform:translateX(-50%);white-space:nowrap;line-height:1}
.mz-row .ago{font-size:12.5px;color:var(--ink2);text-align:right;padding-right:10px;
  font-variant-numeric:tabular-nums;white-space:nowrap}
.mz-row.sel .ago{color:var(--ink);font-weight:700}
.mz-foot{font-size:12px;color:var(--muted);margin-top:10px}
.mz-placard{position:sticky;top:8px}
@media (max-width:980px){.mz-placard{position:static}}
.mz-placard .no{font-size:11.5px;font-weight:700;letter-spacing:.08em;color:var(--muted)}
.mz-placard h3{font-size:28px;font-weight:800;letter-spacing:-.02em;line-height:1.2;
  margin:4px 0 2px;overflow-wrap:anywhere}
.mz-placard .verdict{font-size:13.5px;color:var(--ink2)}
.mz-placard .verdict b{color:var(--ink)}
.mz-bars{display:flex;align-items:flex-end;gap:3px;height:92px;margin-top:14px;
  border-bottom:1px solid var(--border-2)}
.mz-bars span{flex:1 1 0;min-width:0;height:100%;display:flex;flex-direction:column;
  justify-content:flex-end;align-items:center}
.mz-bars i{display:block;width:100%;border-radius:2px 2px 0 0;background:var(--brand);
  opacity:.32}
.mz-bars .pk i{opacity:1}
.mz-bars em{font-size:11.5px;font-weight:700;font-style:normal;color:var(--brand);
  white-space:nowrap;margin-bottom:3px}
.mz-bars .z i{width:3px;height:3px;border-radius:50%;background:var(--base);opacity:1;
  margin-bottom:3px}
.mz-barax{display:flex;justify-content:space-between;font-size:10.5px;
  color:var(--muted);margin:3px 0 4px}
.mz-facts{display:grid;grid-template-columns:1fr 1fr;gap:1px;background:var(--border);
  border:1px solid var(--border);border-radius:12px;overflow:hidden;margin:12px 0 16px}
.mz-facts div{background:var(--surface);padding:10px 12px}
.mz-facts dt{font-size:11.5px;color:var(--muted);font-weight:600}
.mz-facts dd{font-size:14.5px;font-weight:700;margin:1px 0 0;
  font-variant-numeric:tabular-nums}
.mz-facts dd small{display:block;font-size:12px;font-weight:500;color:var(--ink2)}
.mz-h{font-size:11.5px;font-weight:700;color:var(--muted);letter-spacing:.04em;
  margin:14px 0 6px}
.mz-who{display:flex;gap:6px;flex-wrap:wrap}
.mz-who span{font-size:12.5px;font-weight:600;color:var(--ink2);background:var(--plane);
  border-radius:999px;padding:3px 10px}
.mz-who.kin span{background:transparent;border:1px solid var(--border-2)}
.mz-who.kin span.more{border-color:transparent;color:var(--muted);padding-left:2px}
.mz-mail{display:block;padding:8px 0;border-top:1px solid var(--border);
  text-decoration:none}
.mz-h + .mz-mail{border-top:0;padding-top:2px}
.mz-mail .sj{display:block;font-size:13.5px;font-weight:600;color:var(--accent);
  overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.mz-mail:hover .sj{text-decoration:underline}
.mz-mail .mt{display:block;font-size:12px;color:var(--muted);margin-top:1px}
.mz-act{display:flex;gap:8px;flex-wrap:wrap;margin-top:16px}
.mz-btn{font-size:13px;font-weight:600;border-radius:9px;padding:7px 13px;
  text-decoration:none;border:1px solid var(--brand);background:var(--brand);
  color:var(--accent-fg)}
.mz-btn.ghost{background:transparent;color:var(--accent)}
.mz-fade{margin-top:12px}
.mz-fade .fr{display:grid;align-items:center;gap:0 18px;padding:10px 0;
  grid-template-columns:minmax(120px,170px) 120px minmax(150px,210px) minmax(0,1fr);
  border-top:1px solid var(--border)}
.mz-fade .fr > div{min-width:0}
.mz-fade .fr.hd{font-size:12px;color:var(--muted);font-weight:600;border-top:0;
  padding:0 0 6px}
.mz-fade .fw{font-size:13.5px;font-weight:600}
.mz-fade svg{display:block;width:110px;height:26px}
.mz-fade svg path{fill:var(--mark2);opacity:.75}
.mz-fade .q{font-size:12.5px;color:var(--ink2);font-variant-numeric:tabular-nums}
.mz-fade .q b{color:var(--ink)}
.mz-fade .meter{height:5px;border-radius:3px;background:var(--plane);margin-top:5px;
  overflow:hidden}
.mz-fade .meter i{display:block;height:100%;background:var(--mark2);border-radius:3px}
.mz-fade .lm{display:block;font-size:13px;color:var(--accent);font-weight:600;
  overflow:hidden;text-overflow:ellipsis;white-space:nowrap;text-decoration:none}
.mz-fade a.lm:hover{text-decoration:underline}
.mz-fade .lm.none{color:var(--muted);font-weight:500}
.mz-fade .lm small{display:block;font-size:12px;color:var(--muted);font-weight:500}
@media (max-width:760px){.mz-fade .fr{grid-template-columns:1fr 110px;gap:6px 14px}
  .mz-fade .fr.hd{display:none}.mz-fade .lmc,.mz-fade .q{grid-column:1/-1}
  .mz-rows{--mz-l:104px;--mz-r:66px}}
.mz-entry{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;
  margin-top:14px}
@media (max-width:760px){.mz-entry{grid-template-columns:1fr}}
.mz-entry a{display:block;border:1px solid var(--border);border-radius:12px;
  padding:12px 14px;text-decoration:none;color:inherit;background:var(--surface)}
.mz-entry a:hover{background:var(--hover-bg)}
.mz-entry .ew{font-size:16px;font-weight:700;overflow:hidden;text-overflow:ellipsis;
  white-space:nowrap}
.mz-entry .es{display:block;position:relative;height:30px;margin:6px 0 4px}
.mz-entry .es svg{display:block;width:100%;height:30px}
.mz-entry .es path{fill:var(--base)}
.mz-entry .em{font-size:12px;color:var(--muted)}
.mz-entry .em b{color:var(--ink2);font-weight:600}
.mz-more{display:inline-block;margin-top:14px;font-size:13px;font-weight:600;
  color:var(--accent);text-decoration:none}
.mz-more:hover{text-decoration:underline}
.mz-wait p{font-size:14.5px;font-weight:600}
.mz-wait .desc{font-weight:400;margin:12px 0 0}
.mz-wait .meter{height:6px;border-radius:3px;background:var(--plane);overflow:hidden;
  max-width:420px;margin-top:10px}
.mz-wait .meter i{display:block;height:100%;background:var(--brand)}
.note code{background:var(--plane);border-radius:5px;padding:1px 5px;font-size:12px}
"""

# 낱말·조건을 누를 때 화면 전체를 다시 받지 않고 박물관 본문만 갈아 끼운다. 서버가
# 그린 문서를 그대로 옮겨 붙인다 — 문자열을 HTML 로 다시 해석하지 않는다(메일 제목과
# 이름은 남이 쓴 글이다). 스크립트가 없어도 같은 주소로 보통 이동해 똑같이 보인다.
JS = r"""
(function () {
  'use strict';
  var root = document.getElementById('mz-root');
  if (!root) return;
  var timer = 0;
  function swap(url, push) {
    return fetch(url, { credentials: 'same-origin', cache: 'no-store' })
      .then(function (res) { if (!res.ok) throw new Error(res.status); return res.text(); })
      .then(function (text) {
        var next = new DOMParser().parseFromString(text, 'text/html').getElementById('mz-root');
        if (!next) throw new Error('no root');
        var nodes = Array.prototype.slice.call(next.childNodes);
        while (root.firstChild) root.removeChild(root.firstChild);
        nodes.forEach(function (n) { root.appendChild(document.adoptNode(n)); });
        if (push) history.replaceState(null, '', url);
        watch();
      });
  }
  /* 세는 중이면 끝날 때까지 본문만 다시 받는다 */
  function watch() {
    clearTimeout(timer);
    if (!root.querySelector('[data-museum-running]')) return;
    timer = setTimeout(function () {
      swap(location.href, false).catch(function () { location.reload(); });
    }, 1500);
  }
  root.addEventListener('click', function (e) {
    var a = e.target.closest ? e.target.closest('a[data-mz]') : null;
    if (!a || e.defaultPrevented || e.button || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
    e.preventDefault();
    swap(a.href, true).catch(function () { location.href = a.href; });
  });
  watch();
})();
"""
