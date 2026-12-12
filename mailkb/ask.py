"""질문하기 — 저장된 메일에서 근거가 달린 답을 찾는다.

검색은 '그 메일'을 찾아주고 끝나지만 여기서는 '그래서 결론이 뭐였지'에 답한다.
계획을 한 번에 확정하지 않고 **본 뒤에 다음을 정하는 라운드 루프**를 돈다 —
사람이 검색하고, 훑고, 다시 검색하는 순서와 같다. 고정 계획은 사내 용어가
예상과 다를 때나 답이 체인을 따라가야 할 때 그냥 실패한다.

  라운드: 훑기(제목·발신·날짜·스니펫 — 토큰 거의 안 듦)
          → 판단(더 검색 / 이것들 정독 / 충분)
          → 정독(인용 제거 본문) → 반복
  상한: 라운드 MAX_ROUNDS · 정독 MAX_BODIES · 전체 콜 MAX_CALLS
        (모델이 도구를 자유롭게 호출하는 루프가 아니라 호스트가 실행·상한을 강제)

비용은 질문 난이도에 비례한다 — 쉬운 질문은 답변 검증을 포함해 3콜,
어려운 질문은 예산까지 쓴다.

답변은 세 상태다: 확인됨 / 상충함(날짜 다른 근거가 충돌) / 근거 부족.
모든 주장은 그 메일 본문에서 인용을 달아야 하고, **코드가 정독한 본문과 대조**해
통과한 것만 남는다(환각 차단). 검증 통과가 0이면 상태를 근거 부족으로 강등한다 —
강등만 하고 승격은 하지 않는다. 근거 부족일 때도 확인한 사실과 다음 확인처를 준다.
"""

from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path

from . import review
from .clean import quote_context, smart_truncate
from .config import Config
from .distill import _norm_ws
from .store import Store

MAX_ROUNDS = 6            # 검색/정독 판단 라운드 상한
MAX_BODIES = 48           # 정독 누적 상한 — 선택 스레드 시간축 전개 공간 포함
MAX_CALLS = 12            # 조사+답변+검증+조건부 재작성의 전체 상한
ASK_FEATURE_VERSION = 4   # 쟁점 분석 issues[] — 골격을 answer 밖 전용 필드로
READ_PER_ROUND = 10       # 한 라운드에 모델이 고를 최대 통수
HITS_PER_QUERY = 24       # 질의당 훑을 최대 건수 — 정답 후보 재현율 우선
# 잠긴 조사의 검색이 엔진에서 받아 오는 건수. 범위는 **받아 온 뒤에** 거르므로
# 24건만 받으면 메일함 전체의 상위 24건이 남의 메일로 차서 범위 안의 것이 한 통도
# 안 남는다(검토 실측: 70통 스레드 + 같은 낱말의 남의 메일 30통 → 0건). 넉넉히
# 받아 거른 뒤 HITS_PER_QUERY 로 자른다. 그래도 흔한 낱말은 모자랄 수 있어
# 범위 안내(_SCOPE_NOTE)가 `thread:번호` 로 좁히는 법을 알려 준다.
SCOPED_FETCH = 400
# 예산은 **한 콜에 실리는 입력 총량**으로 잡는다. 통당 상한으로는 총량을 못 묶기
# 때문이다 — 같은 3,000자 설정에서 3통이면 10K, 24통이면 75K 로 그냥 늘어난다
# (2026-08-03 실측). 사용자가 아는 값은 "내 백엔드 컨텍스트 창"이지 통당 자수가
# 아니므로, 손잡이를 창 크기 하나로 두고 통당 배분은 코드가 정한다.
#
# 토큰은 셀 수 없다(stdlib only · 백엔드는 CLI). 그래서 추정은 **토큰→자수 변환
# 한 곳에서만** 쓰고, 그 뒤 배분은 조립된 프롬프트의 실제 길이로 맞춘다(_fit).
# 비율이 틀려도 창의 70%나 130%를 쓸 뿐이고 넘기지는 않는다.
ASK_MAX_INPUT_TOKENS = 120_000   # 한 콜 입력 상한. 0 = 제한 없음
CHARS_PER_TOKEN = 1.0     # 보수적 — 한국어는 대략 1자당 0.7~1.5토큰이라 안전 쪽
_ROUND_SHARE = 0.25       # 라운드 콜 몫. 라운드는 '더 읽을까'만 정하면 된다
# 통당 예산 사다리 — 위에서부터 시도해 예산에 맞는 첫 값을 쓴다. 0 = 자르지 않음.
_BODY_LADDER = (0, 8000, 4000, 2000, 1200, 600, 300)
QUOTE_MIN, QUOTE_MAX = 10, 300
COUNTER_TERMS = ("변경", "취소", "최종", "보류", "재검토")
COUNTER_MAX_THREADS = 5
COUNTER_MAX_TERMS = 3
COUNTER_MAX_TIER = 3      # 반전 검색은 tier4(FTS-OR '관련 낮음')를 받지 않는다
COUNTER_OFF_THREAD = 2    # 안 본 스레드에서 새로 정독할 상한
THREAD_EXPAND_MAX = 12    # 선택 스레드별 최초·최신·상태 신호 정독 상한
ASK_NOTES_TOP = 3         # 프롬프트에 실을 내 노트 상한 (직접 지목 스레드는 무조건)
ASK_NOTE_CHARS = 500      # 노트 한 건당 싣는 길이 — 템플릿상 요지가 앞에 온다
ASK_KNOWLEDGE_TOP = 3     # 프롬프트에 실을 지식 상한 — 노트와 같은 결정론 선정
ASK_KNOWLEDGE_CHARS = 600 # 지식 한 건당 싣는 길이(보강된 본문이라 노트보다 김)
# 메모(2026-11-18) — 건수·길이는 지식의 값을 그대로 썼다. **메모로 따로 잰 숫자가
# 아니다**(데모에서만 돌려 봤다). 메모는 길어질 수 있어 넘치면 앞·뒤를 나눠 싣는다.
ASK_MEMO_TOP = 3          # 프롬프트에 실을 메모 상한
ASK_MEMO_CHARS = 600      # 메모 한 건당 싣는 길이(제목 줄 제외)
# 인용 앞뒤로 원문에서 떼어 붙일 문맥(자). 인용만으로는 조건·전제·후속이 안 보여
# 사용자가 메일을 다시 열게 된다(2026-08-03 지적). 실측: 100 이면 조건까지 들어오고
# 250 은 과하다. 모델이 아니라 코드가 원문을 복사하므로 환각 위험이 0 이다.
QUOTE_CONTEXT = 120

ANALYSIS_SYSTEM = review.MAIL_EVIDENCE_SYSTEM + """
질문의 현재 답을 찾는 것이 목표다. 오래된 값보다 최신 변경·취소·최종 결정을 우선하고,
서로 다른 시점의 값은 현재 값과 변경 이력으로 분리한다. 답을 못 찾았을 때만 근거
부족으로 끝내며, 검색 후보에 있는 관련 스레드는 시간순으로 확인한다."""

_STEP_SCHEMA = {
    "type": "object",
    "properties": {
        "action": {"type": "string", "enum": ["search", "read", "answer"]},
        "queries": {"type": "array", "items": {"type": "string"}},
        "ids": {"type": "array", "items": {"type": "integer"}},
        "why": {"type": "string"},
    },
    "required": ["action"],
}
_ANSWER_SCHEMA = {
    "type": "object",
    "properties": {
        "state": {"type": "string", "enum": ["확인됨", "상충함", "근거 부족"]},
        "headline": {"type": "string"},
        "answer": {"type": "string"},
        "claims": {"type": "array", "items": {"type": "object"}},
        "conflicts": {"type": "array", "items": {"type": "object"}},
        "open": {"type": "array", "items": {"type": "object"}},
        "issues": {"type": "array", "items": {"type": "object"}},
        "leads": {"type": "array", "items": {"type": "object"}},
    },
    "required": ["state", "answer", "claims", "conflicts", "leads"],
}
_ROLES = ("결론", "근거", "배경")
_VERIFY_SCHEMA = {
    "type": "object",
    "properties": {
        "supported": {"type": "array", "items": {"type": "string"}},
        "answer_supported": {"type": "boolean"},
    },
    "required": ["supported", "answer_supported"],
}

_DSL = """- 사람:   from:이름|주소   to:이름|주소   cc:이름|주소
- 기간:   after:YYYY[-MM[-DD]]   before:…   on:…   (after=이후 포함, before=이전 배타)
- 상태:   is:unread  is:read  is:sent  is:received  is:flagged
- 첨부:   has:attachment   file:파일명일부
- 스레드: thread:번호
- 내용:   맨 키워드(공백 구분)  ·  "정확한 구"
- 한국어 trigram 은 3글자 미만 단어를 잘 못 잡는다. 3글자 이상 핵심어를 쓰고 한↔영을 함께."""

STEP = """당신은 저장된 업무 메일에서 질문의 답을 찾는 조사관이다. 다음 한 걸음만 정하라.

[질문] {question}
[오늘] {today}
{previous}{memory}{rules}{scope}
[검색 DSL]
{dsl}

[이미 실행한 질의]
{queries}

[찾은 메일 — 아직 본문 안 읽음]
{hits}

[정독한 본문]
{read}

[남은 예산] 라운드 {round}/{max_rounds} · 정독 {nread}/{max_bodies}

[규칙]
- 근거가 부족하면 action=search — 한 번에 2~3개 질의를 **서로 다른 각도**로 내라
  (전부 실행된다). 질문의 단어가 메일의 단어와 같다고 가정하지 마라: 동의어·사내
  용어·한↔영 표기를 바꿔 보고, 코드명은 하이픈/공백 변형(NPX-200↔NPX 200)을 함께
  시도하라. 본문 키워드가 안 잡히면 **사람 축**(from:담당자 + 짧은 키워드)이나
  **기간 축**(after:/before:)으로 틀어라. 같은 질의를 반복하지 마라.
- '변경·취소·보류·최종·재검토' 같은 **갱신 신호는 최소 한 번 따로 검색**하라.
  오래된 메일 하나로 현재 상태를 단정하는 것이 가장 흔한 오답이다.
- 유망한 후보가 보이면 action=read 로 메일 번호를 지정(최대 {read_per_round}개).
  **위 목록에 있는 번호만** 읽을 수 있다. 같은 스레드의 다른 메일이 필요하면
  먼저 `thread:번호` 로 검색해 목록에 올려라.
- 답할 수 있거나, 더 찾아도 없을 것 같으면 action=answer.

[출력] JSON 객체 하나만. 코드펜스·설명 금지:
{{"action": "search"|"read"|"answer", "queries": ["질의"], "ids": [번호], "why": "한 줄"}}
"""

# 잠긴 조사(쟁점 분석·인물 브리핑)의 조사 콜에만 붙는다. 범위 밖 결과는 목록에
# 오르지 않으니(_search 의 allowed_ids) 모델이 그 사실을 모르면 질의를 바꿔 가며
# 라운드를 헛쓴다 — STEP 의 "틀어라"·"갱신 신호는 따로 검색하라"가 그쪽으로 민다.
_SCOPE_NOTE = (
    "\n[범위] 이 조사는 범위가 잠겨 있다 — {what}. 검색해도 **이 범위 안의 메일만** "
    "목록에 오른다.\n범위 안에서 더 찾으려면 `thread:번호 키워드` 처럼 좁혀라. "
    "결과가 없다고 질의를 바꿔 가며 반복하지 마라.\n")

ANSWER = """당신은 저장된 업무 메일만 근거로 질문에 답한다. 아래 본문 밖의 지식은 쓰지 않는다.

[질문] {question}
[오늘] {today}
[근거 시간축] {span}
{previous}{memory}{rules}
[정독한 본문]
{read}

[찾았지만 읽지 않은 목록 — leads 후보]
{hits}

[규칙]
- **headline** — 질문에 대한 답 한 줄(30자 내외). 답을 못 찾았으면 빈 문자열.
- **answer** — 경위 3~6문장. 결정에 붙은 **조건·기한·예외·수치를 반드시** 쓴다.
  이것이 빠지면 사용자가 메일을 다시 열게 된다. **최신 메일이 이전을 뒤집을 수
  있으니 날짜를 보라** — 현재 값과 변경 이력을 구분해 쓴다.
  answer 안에 메일 번호(#12)를 적지 마라 — claims 가 그 일을 한다.
- **claims** — 각 항목에 mid + quote + role.
    quote 는 그 메일 본문에서 **그대로 복사한 연속 구절**이고, 그 문장만 읽어도
    뜻이 서는 **완결 문장 1~2개**로 잡아라. 조각을 내면 사용자가 메일을 다시 연다.
    서로 다른 메일의 문장을 하나의 quote 로 합치지 마라.
    `…(중략 — N자)…`·`…(표 잘림 …)` 표시를 **가로질러 인용하지 마라** — 원문에는
    그런 연속 문자열이 없어 그 항목이 통째로 버려진다.
    text 는 라벨이 아니라 **문장**으로 쓴다("QAT 로 확정"이 아니라 "김민수 팀장이
    07-26 에 QAT 로 확정했고 고객 데이터 8/5 수령이 전제").
    role 은 결론(답 그 자체) · 근거(그 결론의 이유) · 배경(주변 사실) 중 하나.
- **open** — 메일에 **명시된** 열린 것(기한·요청·미결)만. 추론하지 마라. 없으면 [].
- **state** 는 셋 중 하나:
    확인됨    — 근거가 일관되고 뒤집는 메일이 없다
    상충함    — 날짜가 다른 근거가 서로 다른 값을 말한다 → conflicts 를 **2개 이상**
                채워라(1개면 상충이 아니다)
    근거 부족 — 답을 말하는 메일이 없다. **추측하지 마라.** answer 에 무엇이
                확인되지 않는지 쓰고, 확인된 주변 사실은 claims 에, 다음 확인처는
                leads 에 담아라.
- 본문 머리의 `이 스레드 N통 중 M통 열람` 은 **덜 봤다는 뜻**이다. 그 스레드의
  사실은 단정하지 말고 leads 로 넘겨라.
- 질문에 필요 없는 개인정보(주소 등)는 반복하지 마라.
{guide}
[출력] JSON 객체 하나만. 코드펜스·설명 금지:
{{"state": "확인됨|상충함|근거 부족",
  "headline": "한 줄 결론",
  "answer": "3~6문장",
  "claims":    [{{"text": "주장 문장", "mid": 12, "quote": "원문 인용", "role": "결론"}}],
  "conflicts": [{{"label": "먼저|나중", "value": "값", "mid": 12, "quote": "원문 인용"}}],
  "open":      [{{"text": "열린 것", "mid": 12, "quote": "원문 인용"}}],
  "leads":     [{{"tid": 34, "why": "여기를 보면 되는 이유"}}]}}
"""


VERIFY = """당신은 답변 작성자가 아니라 보수적인 근거 검증기다.
각 항목의 statement 가 quote 에서 직접 확인되는 경우만 supported 에 넣어라.

[판정 규칙]
- quote 에 같은 단어가 있다는 이유만으로 통과시키지 마라.
- 부정·조건·예정·제안·완료를 구분한다. 의미가 바뀌거나 중요한 조건이 빠지면 탈락이다.
- answer_supported 는 답변의 모든 사실 주장이 아래 인용들의 결합으로 직접 뒷받침될
  때만 true 다. 하나라도 추측·과장·근거 없는 최신성 판단이 있으면 false 다.
- 외부 지식과 상식은 쓰지 않는다.

[질문]
{question}

[검증할 답변]
{answer}

[검증할 항목]
{items}

[출력] JSON 객체 하나만. 코드펜스·설명 금지:
{{"supported": ["c0", "x0"], "answer_supported": true|false}}
"""

REPAIR = """검증을 통과한 메일 근거만 사용해 답변을 다시 쓴다.

[질문]
{question}

[상태]
{state}

[검증된 근거]
{evidence}

[규칙]
- 3~6문장, 결론부터 쓴다.
- 결정에 붙은 **조건·기한·예외·수치**는 빠뜨리지 마라 — 다만 근거의 text·quote
  안에 있는 것만 쓴다. 이것이 빠지면 사용자가 메일을 다시 열게 된다.
- 근거의 text·value·quote 밖의 사실이나 최신성 판단을 추가하지 않는다.
- 메일 번호(#12)는 적지 마라 — 근거 목록이 그 일을 한다.
- 상충함이면 날짜가 다른 값을 함께 제시하고 현재 값을 임의로 고르지 않는다.
- 근거 부족이면 확인되지 않은 결론과 확인된 주변 사실을 구분한다.

[출력] JSON 객체 하나만:
{{"answer": "..."}}
"""

_REPAIR_SCHEMA = {
    "type": "object",
    "properties": {"answer": {"type": "string"}},
    "required": ["answer"],
}


# ───────────────────────────────────────────────── 조사 루프

def _fmt_hits(hits: dict) -> str:
    if not hits:
        return "(없음)"
    out = []
    for h in list(hits.values())[:60]:
        snip = re.sub(r"\s+", " ", (h["snippet"] or ""))[:120]
        out.append(f"#{h['id']} [스레드 {h['thread_id']}] {h['sent_on'][:16]} "
                   f"{'나(발신)' if h['is_sent'] else h['sender']}: {h['subject']}"
                   + (f" — {snip}" if snip else ""))
    return "\n".join(out)


def _fmt_read(read: dict, limit: int = 0, totals: dict | None = None) -> str:
    """정독 본문 블록. limit=0 이면 자르지 않는다(전문).

    totals(스레드별 전체 통수)를 주면 **몇 통 중 몇 통을 봤는지** 적는다 —
    조각만 보고 있다는 사실을 모델이 알아야 "더 읽자"를 고를 수 있다. 요약을
    지어 넣는 것보다 정직하고 비용이 0 이다(2026-08-03)."""
    if not read:
        return "(아직 없음)"
    seen = _seen_counts(read)
    out = []
    for m in sorted(read.values(), key=lambda x: (x["sent_on"], x["id"])):
        who = "나(발신)" if m["is_sent"] else m["sender"]
        tid = m["thread_id"]
        part = ""
        if totals and totals.get(tid, 0) > seen.get(tid, 0):
            part = f" · 이 스레드 {totals[tid]}통 중 {seen[tid]}통 열람"
        body = smart_truncate(m["body"], limit) if limit else m["body"]
        out.append(f"[#{m['id']} · 스레드 {tid} · {m['sent_on'][:16]} · {who}{part}] "
                   f"{m['subject']}\n{body}")
    return "\n\n".join(out)


def _fit(build, budget: int) -> str:
    """예산(자)에 맞는 프롬프트 — 통당 예산을 낮춰 가며 **실제 길이를 재서** 고른다.

    토큰 추정은 budget 을 만들 때 한 번 쓰이고, 여기서는 조립 결과의 정확한
    문자 수만 본다. 그래서 비율이 다소 틀려도 창을 넘기지 않는다.
    사다리 바닥에서도 넘으면 그대로 보낸다 — 정독 통수를 줄이는 것은 조사
    품질을 깎는 일이라, 그 판단까지 여기서 하지 않는다(실패는 로그에 남는다).
    """
    out = build(_BODY_LADDER[0])
    if not budget or len(out) <= budget:
        return out
    for per in _BODY_LADDER[1:]:
        out = build(per)
        if len(out) <= budget:
            return out
    return out


def _evidence_span(read: dict) -> str:
    """근거의 시간 범위 한 줄 — "최신이 이전을 뒤집는다"를 적용할 재료.

    지금까지는 그 규칙을 지시만 하고 날짜는 24개 헤더에서 직접 찾게 했다."""
    if not read:
        return "(아직 없음)"
    days = sorted((m["sent_on"] or "")[:10] for m in read.values() if m["sent_on"])
    if not days:
        return "(날짜 없음)"
    span = days[0] if days[0] == days[-1] else f"{days[0]} ~ {days[-1]}"
    return f"{span} · {len(read)}통"


def _seen_counts(read: dict) -> dict:
    """정독한 스레드별 열람 통수 — 부분 열람 표기와 '기준' 줄이 공유한다."""
    seen: dict[int, int] = {}
    for m in read.values():
        seen[m["thread_id"]] = seen.get(m["thread_id"], 0) + 1
    return seen


def _thread_totals(store: Store, read: dict) -> dict:
    """정독한 스레드들의 전체 통수 — '조각을 보고 있다'를 알리는 재료."""
    tids = {m["thread_id"] for m in read.values()}
    if not tids:
        return {}
    marks = ",".join("?" * len(tids))
    return {r["thread_id"]: r["n"] for r in store.db.execute(
        f"SELECT thread_id, COUNT(*) n FROM messages "
        f"WHERE thread_id IN ({marks}) GROUP BY thread_id", list(tids))}


def _search(store: Store, cfg: Config, query: str, hits: dict,
            max_tier: int = 4, deny: frozenset = frozenset(),
            allowed_ids: set[int] | None = None) -> int:
    """질의 실행 → 훑기 목록에 추가(본문 없이 메타+스니펫). 새로 추가된 건수.

    max_tier 는 관련도 하한 — store.search 의 tier(1 연속구 · 2 FTS-AND ·
    3 LIKE-AND · 4 FTS-OR '관련 낮음') 중 그보다 느슨한 등급을 버린다. 기본 4 는
    전량 수용이라 모델이 직접 고른 질의는 지금까지와 똑같이 동작한다.
    deny 는 숨긴 스레드 집합(ask 가 1회 계산) — 프롬프트에 실리기 전에 거른다.
    allowed_ids 는 잠긴 범위(쟁점 분석·인물 브리핑) — 그 밖의 메일은 훑기 목록에
    오르지 못한다. 목록에 없는 번호는 read 가 받지 않으므로 **여기가 관문**이다.
    """
    added = 0
    try:
        rows = store.search(
            query, HITS_PER_QUERY if allowed_ids is None else SCOPED_FETCH)
    except Exception:                      # 파서·FTS 오류는 그 질의만 건너뜀
        return 0
    for r in rows:
        if r["id"] in hits:
            continue
        if r["thread_id"] in deny:
            continue
        if allowed_ids is not None and r["id"] not in allowed_ids:
            continue
        if (r["tier"] if "tier" in r.keys() else 0) > max_tier:
            continue
        if not r["is_sent"] and cfg.is_noise(r["sender_addr"] or ""):
            continue
        hits[r["id"]] = {
            "id": r["id"], "thread_id": r["thread_id"], "subject": r["subject"] or "",
            "sender": r["sender_name"] or r["sender_addr"] or "",
            "sent_on": r["sent_on"] or "", "is_sent": bool(r["is_sent"]),
            "snippet": r["snippet"] if "snippet" in r.keys() else "",
        }
        added += 1
        if added >= HITS_PER_QUERY:        # 넉넉히 받아 온 잠긴 검색만 여기 닿는다
            break
    return added


def _seed(store: Store, cfg: Config, ids: list[int], hits: dict,
          include_noise: bool = False, deny: frozenset = frozenset()) -> int:
    """검색 없이 훑기 목록을 채운다(본문은 아직 안 읽음) — 범위가 정해진 조사용.

    include_noise: 사용자가 대상을 직접 지목한 조사(메일 분석)에서는 노이즈
    필터를 끈다 — 안 그러면 노이즈 발신자의 메일을 분석할 때 정작 그 메일이
    조사 목록에서 빠진다(실측: 훑기 0통으로 시작하는 빈 분석)."""
    n = 0
    for m in store.messages_by_ids(ids[:SEED_MAX]):
        if m["id"] in hits:
            continue
        if m["thread_id"] in deny:
            continue
        if (not include_noise and not m["is_sent"]
                and cfg.is_noise(m["sender_addr"] or "")):
            continue
        hits[m["id"]] = {
            "id": m["id"], "thread_id": m["thread_id"], "subject": m["subject"] or "",
            "sender": m["sender_name"] or m["sender_addr"] or "",
            "sent_on": m["sent_on"] or "", "is_sent": bool(m["is_sent"]),
            "snippet": re.sub(r"\s+", " ", (m["new_content"] or ""))[:120],
        }
        n += 1
    return n


def _read(store: Store, ids: list[int], hits: dict, read: dict,
          limit: int = READ_PER_ROUND, deny: frozenset = frozenset()) -> int:
    """지정 메일 정독 — 인용 제거 본문을 read 에 적재. 새로 읽은 통수.

    deny 검사는 여기가 **최종 방어선**이다 — 이어 묻기의 부모 답변 승계
    (read_ids: 숨기기 전에 캐시된 목록일 수 있다)도 이 함수를 지나므로,
    여기서 걸러야 과거 캐시 경유로 숨긴 본문이 되살아나지 않는다."""
    want = [i for i in ids if i not in read][:limit]
    if not want:
        return 0
    n = 0
    rows = sorted(store.messages_by_ids(want),
                  key=lambda m: ((m["sent_on"] or ""), m["id"]))
    for m in rows:
        if m["thread_id"] in deny:
            continue
        body = (m["new_content"] or "").strip()
        if not body:
            continue
        read[m["id"]] = {
            "id": m["id"], "thread_id": m["thread_id"], "subject": m["subject"] or "",
            "sender": m["sender_name"] or m["sender_addr"] or "",
            "sent_on": m["sent_on"] or "", "is_sent": bool(m["is_sent"]), "body": body,
        }
        hits.pop(m["id"], None)            # 읽은 것은 훑기 목록에서 빼 중복 노출 방지
        n += 1
    return n


def _thread_evidence_ids(store: Store, tids: list[int], read: dict,
                         allowed_ids: set[int] | None = None,
                         deny: frozenset = frozenset()) -> list[int]:
    """선택 스레드의 시간축을 펼칠 정독 id.

    최신 메시지만 읽으면 최초 제안과 변경 전 값을 잃고, 전부 읽으면 긴 스레드 하나가
    예산을 독점한다. 스레드별로 최초 1통·최신 6통·결정/기한/철회/완료 신호를 우선해
    상한 안에서 합친다.

    deny 필수 — 이 함수는 thread_id 로 messages 를 직접 SELECT 해 노이즈 필터도
    우회하는 유일한 경로다. 여기서 안 거르면 숨긴 스레드가 통째로 실린다.
    """
    out: list[int] = []
    for tid in tids:
        if tid in deny:
            continue
        rows = store.db.execute(
            """SELECT m.id, m.sent_on,
                      COALESCE(f.has_decision,0) has_decision,
                      COALESCE(f.has_deadline,0) has_deadline,
                      COALESCE(f.has_withdrawal,0) has_withdrawal,
                      COALESCE(f.has_completion,0) has_completion
               FROM messages m
               LEFT JOIN message_features f ON f.message_id=m.id
               WHERE m.thread_id=?
               ORDER BY m.sent_on ASC, m.id ASC""", (tid,)).fetchall()
        if allowed_ids is not None:
            rows = [r for r in rows if r["id"] in allowed_ids]
        if not rows:
            continue
        chosen = {rows[0]["id"]}
        chosen.update(r["id"] for r in rows[-6:])
        for r in reversed(rows):
            if (r["has_decision"] or r["has_deadline"]
                    or r["has_withdrawal"] or r["has_completion"]):
                chosen.add(r["id"])
            if len(chosen) >= THREAD_EXPAND_MAX:
                break
        order = {r["id"]: i for i, r in enumerate(rows)}
        keep = sorted(chosen, key=order.get)
        out.extend(mid for mid in keep if mid not in read)
    return out


def _counter_search(store: Store, cfg: Config, question: str, queries: list[str],
                    hits: dict, read: dict,
                    allowed_ids: set[int] | None = None,
                    deny: frozenset = frozenset()) -> list[str]:
    """최종 답변 전 갱신·반전 근거를 호스트가 직접 찾고 정독한다.

    모델이 곧바로 answer 를 택해도 이미 본 관련 스레드는 끝까지 펼친다. 모델 질의에
    갱신 단어가 없으면 같은 검색 축에 변경·취소·최종 신호를 붙여 별도로 확인한다.

    앵커에 단어를 덧붙이면 AND 매치가 되레 깨져 store.search 가 tier4(FTS-OR)로
    폴백한다 — 질문이 구체적일수록 무관한 메일이 쏟아지는 뒤집힌 특성이다. 그래서
    관련도 하한(COUNTER_MAX_TIER)을 걸고, 안 본 스레드의 정독은 따로 상한을 둔다.
    이 검색의 본래 이득은 '이미 본 스레드의 나중 메일'이라 그쪽은 제한하지 않는다.
    """
    counter: list[str] = []
    # 시간축 전개는 모델이 실제로 정독한 스레드가 기준이다. 아직 아무것도 읽지
    # 않은 경우에만 상위 훑기 후보를 사용해, 무관한 후보 4개가 본문 예산을
    # 잠식하지 않게 한다.
    evidence_pool = list(read.values()) or list(hits.values())
    seen_tids = {int(m.get("thread_id") or 0) for m in evidence_pool}
    seen_tids.discard(0)
    tids = []
    for m in evidence_pool:
        tid = int(m.get("thread_id") or 0)
        if tid and tid not in tids:
            tids.append(tid)
        if len(tids) >= COUNTER_MAX_THREADS:
            break

    forced = [f"thread:{tid}" for tid in tids]
    if not any(any(term in q for term in COUNTER_TERMS) for q in queries):
        anchor = (queries[-1] if queries else question).strip()
        forced.extend(f"{anchor} {term}" for term in COUNTER_TERMS[:COUNTER_MAX_TERMS])

    new_ids: list[int] = []
    for query in forced:
        if not query or query in queries or query in counter:
            continue
        before = set(hits)
        _search(store, cfg, query, hits, max_tier=COUNTER_MAX_TIER, deny=deny)
        if allowed_ids is not None:
            for mid in set(hits) - before:
                if mid not in allowed_ids:
                    hits.pop(mid, None)
        counter.append(query)
        new_ids.extend(i for i in hits if i not in before and i not in read)
        for mid in read:
            hits.pop(mid, None)

    # 이미 훑기 목록에 있던 미정독 메일도 포함해야 한다. 종전에는 새 검색으로
    # 추가된 id만 읽어, 최초 검색 5위에 있던 최종 결정 메일이 끝까지 후보로만
    # 남는 실패가 있었다.
    same = _thread_evidence_ids(store, tids, read, allowed_ids, deny=deny)
    off = []
    for i in new_ids:
        tid = int((hits.get(i) or {}).get("thread_id") or 0)
        if tid not in seen_tids:
            off.append(i)
    want = list(dict.fromkeys(same + off[:COUNTER_OFF_THREAD]))

    room = max(0, MAX_BODIES - len(read))
    if room and want:
        _read(store, want, hits, read, limit=room, deny=deny)
    return counter


def _quote_ok(read: dict, mid: int, quote: str) -> bool:
    """인용 검증 — **정독한 그 메일 본문**과 대조(메시지 단위, 스레드 단위보다 엄격)."""
    q = _norm_ws(quote)
    if not (QUOTE_MIN <= len(q)):
        return False
    m = read.get(mid)
    return bool(m) and q in _norm_ws(m["body"])


def _verify(rows, read: dict, keys=("text",), pad: int = QUOTE_CONTEXT) -> list[dict]:
    """인용이 통과한 항목만. mid·quote 없거나 대조 실패면 버린다.

    통과한 항목에는 **원문에서 떼어 온 앞뒤 문맥**을 붙인다(context) — 인용
    조각만으로는 조건·전제가 안 보여 사용자가 메일을 다시 열기 때문이다.
    read[mid]["body"] 는 절단 전 원문이라 그대로 쓸 수 있다."""
    out = []
    for it in rows or []:
        if not isinstance(it, dict):
            continue
        try:
            mid = int(it.get("mid"))
        except (TypeError, ValueError):
            continue
        quote = str(it.get("quote") or "").strip()[:QUOTE_MAX]
        if not _quote_ok(read, mid, quote):
            continue
        item = {"mid": mid, "quote": quote, "thread_id": read[mid]["thread_id"],
                "sent_on": read[mid]["sent_on"], "sender": read[mid]["sender"],
                "subject": read[mid]["subject"]}
        if it.get("role"):                 # claims 만 갖는다 — 있으면 실어 보낸다
            item["role"] = str(it["role"]).strip()
        try:                               # 쟁점 분석의 근거-쟁점 연결(1-based)
            item["issue"] = int(it["issue"])
        except (KeyError, TypeError, ValueError):
            pass
        ctx = quote_context(read[mid]["body"], quote, pad) if pad else None
        if ctx:
            # 문맥은 **표시용**이라 줄바꿈을 접는다 — 원문 개행이 그대로 오면
            # CLI 들여쓰기가 깨지고 웹에서도 문단이 어긋난다. 인용 자체는
            # 검증을 통과한 값이므로 손대지 않는다.
            flat = lambda t: " ".join((t or "").split())
            item["context"] = {"pre": flat(ctx[0]), "post": flat(ctx[2])}
            # 인용도 같이 접는다 — 대조는 공백을 무시하므로(_quote_ok) 접어도
            # 검증 가능성이 그대로다. 종결부호를 흡수한 형태로 맞춰 둔다.
            item["quote"] = flat(ctx[1])
        ok = True
        for k in keys:
            v = str(it.get(k) or "").strip()
            if not v:
                ok = False
                break
            item[k] = v[:400]
        if ok:
            out.append(item)
    return out


_ISSUE_STATES = ("합의", "해소", "진행 중", "보류", "평행선")


def _clean_issues(rows, claims: list[dict]) -> list[dict]:
    """쟁점 분석 골격 — 검증 통과 근거가 하나도 없으면 쟁점 목록도 내지 않는다
    (headline 과 같은 원칙: 근거 없는 결론은 내지 않는다).

    이 필드가 answer 와 분리된 이유: 쟁점명·상태는 여러 메일을 종합한 판정이라
    인용 하나로 증명되지 않아, answer 에 실으면 검증기가 기각하고 재작성·폴백이
    구조를 지운다(2026-08-09 실측). status 는 어휘 밖이면 비운다 — 틀린 판정
    칩을 다는 것보다 칩이 없는 편이 낫다."""
    if not claims:
        return []
    out = []
    for it in rows or []:
        if not isinstance(it, dict):
            continue
        title = str(it.get("title") or "").strip()
        if not title:
            continue
        status = " ".join(str(it.get("status") or "").split())
        if status == "진행중":
            status = "진행 중"
        if status not in _ISSUE_STATES:
            status = ""
        out.append({"title": title[:80], "status": status,
                    "note": str(it.get("note") or "").strip()[:500]})
    return out[:8]


def _semantic_verify(cmd: list[str], question: str, answer: str,
                     claims: list[dict], conflicts: list[dict],
                     effort_flag: str | None = None,
                     on_event=None, cancel=None) -> tuple:
    """별도 AI 판정으로 주장-인용 함의와 답변 전체의 근거 충족 여부를 확인한다.

    (claims, conflicts, answer_supported, checked). checked 는 판정이 실제로
    나왔는지다 — **검증기 고장은 '거부' 와 다르게 다룬다**. 호출 실패·응답 파손이면
    인용 대조를 이미 통과한 근거를 그대로 남기고 checked=False 로 알린다(그 근거는
    v2 이전의 보증을 그대로 만족한다). answer_supported 는 False 라 호출부가 모델
    자유 서술 대신 _safe_answer 로 갈아끼우므로 보수성은 유지된다.
    """
    items = []
    for i, claim in enumerate(claims):
        items.append({"id": f"c{i}", "statement": claim["text"],
                      "quote": claim["quote"], "sent_on": claim["sent_on"]})
    for i, conflict in enumerate(conflicts):
        items.append({"id": f"x{i}", "statement": conflict["value"],
                      "quote": conflict["quote"], "sent_on": conflict["sent_on"]})
    if not items:
        return [], [], False, False

    try:
        verdict = review._parse_json_obj(review.ai_run(
            cmd, VERIFY.format(
                question=question,
                answer=answer,
                items=json.dumps(items, ensure_ascii=False),
            ),
            timeout=240, retries=1,
            system_prompt=ANALYSIS_SYSTEM, json_schema=_VERIFY_SCHEMA,
            effort="high", effort_flag=effort_flag,
            on_event=on_event, cancel=cancel,
        ))
    except review.AIError:                 # 검증기 고장 — 조사 8콜을 통째로 버리지 않는다
        return claims, conflicts, False, False
    if not verdict:                        # 응답 파손도 '전량 거부' 로 읽지 않는다
        return claims, conflicts, False, False
    valid_ids = {item["id"] for item in items}
    supported = {
        str(i) for i in (verdict.get("supported") or [])
        if str(i) in valid_ids
    }
    kept_claims = [c for i, c in enumerate(claims) if f"c{i}" in supported]
    kept_conflicts = [c for i, c in enumerate(conflicts) if f"x{i}" in supported]
    return (kept_claims, kept_conflicts,
            verdict.get("answer_supported") is True, True)


def _safe_answer(state: str, claims: list[dict], conflicts: list[dict]) -> str:
    """검증되지 않은 자유 서술 대신 통과한 구조화 근거만으로 답을 만든다."""
    if state == "상충함" and conflicts:
        vals = "; ".join(
            f"{c['sent_on'][:10]} {c['value']}" for c in conflicts
        )
        return f"메일에 서로 다른 근거가 있습니다: {vals}."
    if claims:
        facts = " · ".join(c["text"] for c in claims)
        if state == "근거 부족":
            return f"질문의 결론은 확인하지 못했습니다. 확인된 주변 사실: {facts}."
        return f"메일에서 확인된 내용: {facts}."
    return "저장된 메일에서 질문에 답할 수 있는 근거를 확인하지 못했습니다."


# 재작성본 검증 — **코드가 한다**(2026-08-25). 종전에는 이 자리에 AI 검증 콜이
# 한 번 더 있었다(재작성 → 같은 검증기 재통과). 6질문 실측에서 그 콜은 질문당
# 38초(전체의 16%)를 쓰고 `answer_supported` 불리언 하나만 남겼다 — 항목별 탈락
# 목록은 코드가 받아서 버렸다. 게다가 1차 검증과 판정이 어긋났다: 한 질문에서
# **방금 통과시킨 근거 8개 중 5개**를 다시 탈락시켰고 그중엔 핵심 결론도 있었다.
# 같은 입력에 두 번 물어 다른 답을 받는 관문은 관문이 아니다.
#
# 대신 일간 머리글(review._exec_verify)과 같은 기법을 쓴다: 재작성은 **검증을
# 통과한 근거만**을 재료로 받으므로, 그 재료 밖의 수치·날짜가 문장에 나타나면
# 모델이 없는 사실을 지어낸 것이다. 그 문장만 버린다. 판단 문장(수치 없는 서술)은
# 재료 안에서 나온 것이라 손대지 않는다.
#
# 검사 대상은 **단위가 붙은 수량과 날짜**뿐이다. 자릿수만 보고 고르면(일간의
# 첫 판처럼 `\d{3,}`) 이름에 박힌 숫자를 수량으로 오인한다 — 검증 하네스에서
# "NPX-200 … 7/21 로 확정" 한 문장이 통째로 버려졌다. 근거에 'NPX-200'이 없고
# '200'만 대조했기 때문이다. CVE-2026-31337·ISO 21434·FW 2.3·v2 가 같은 함정이다.
# 단위(건·주·%·ps…)가 붙은 수는 이름이 아니라 주장이라, 지어내면 잡아야 하는
# 바로 그 값이다. 실제 관측된 지어내기도 이 축이었다(없는 날짜를 붙인 답변).
_ANS_DATE_RX = re.compile(r"\d{4}[-/.]\s*(\d{1,2})[-/.]\s*(\d{1,2})"
                          r"|(?<![\d-])(\d{1,2})\s*[/월]\s*(\d{1,2})\s*일?(?![\d-])")
_ANS_UNITS = ("건", "통", "명", "개", "일", "주", "개월", "시간", "분", "초",
              "배", "원", "억", "만", "ps", "ns", "us", "ms", "GB", "TB", "MB", "KB")
_ANS_NUM_RX = re.compile(
    r"\d+(?:\.\d+)?\s*%p?"                        # 3.2% · 94% · 0.3%p
    r"|\d+(?:,\d{3})+"                             # 1,847 (자릿점은 이름에 안 쓴다)
    r"|\d+(?:\.\d+)?\s*(?:" + "|".join(_ANS_UNITS) + r")(?![A-Za-z0-9])")
_ANS_SENT_RX = re.compile(r"(?<=[.!?])\s+")


def _ans_norm(text: str) -> str:
    """대조용 평탄화 — 공백·쉼표는 표기 차이일 뿐이라 지운다."""
    return re.sub(r"[\s,]", "", text or "")


def _ans_dates(text: str) -> set:
    """(월, 일) 집합. 2026-07-21 · 7/21 · 7월 21일을 같은 것으로 본다."""
    out = set()
    for m in _ANS_DATE_RX.finditer(text or ""):
        mm, dd = (m.group(1), m.group(2)) if m.group(1) else (m.group(3), m.group(4))
        try:
            out.add((int(mm), int(dd)))
        except (TypeError, ValueError):
            continue
    return out


def _grounded(answer: str, claims: list[dict],
              conflicts: list[dict]) -> tuple[str, int]:
    """(근거 안에서만 쓴 문장들, 버린 문장 수).

    근거는 재작성에 넘긴 것과 같다 — text·quote·발신일. 전부 버려지면 빈 문자열을
    돌려주고, 호출부가 _safe_answer 로 간다(종전 answer_supported=False 와 같은 길).
    """
    ground_parts, ground_dates = [], set()
    for c in list(claims) + list(conflicts):
        for key in ("text", "value", "quote"):
            if c.get(key):
                ground_parts.append(str(c[key]))
        sent_on = str(c.get("sent_on") or "")
        ground_parts.append(sent_on)
        ground_dates |= _ans_dates(sent_on)
    ground = _ans_norm(" ".join(ground_parts))
    ground_dates |= _ans_dates(" ".join(ground_parts))

    kept, dropped = [], 0
    for sent in _ANS_SENT_RX.split(answer or ""):
        if not sent.strip():
            continue
        # 날짜 표기는 날짜로만 본다 — '7월 21일'의 '21일'을 수량으로 또 재면
        # 근거가 '7/21'일 때 멀쩡한 문장이 떨어진다(테스트로 잡은 이중 계산).
        probe = _ANS_DATE_RX.sub(" ", sent)
        bad = any(_ans_norm(n) not in ground for n in _ANS_NUM_RX.findall(probe))
        bad = bad or not _ans_dates(sent) <= ground_dates
        if bad:
            dropped += 1
            continue
        kept.append(sent.strip())
    return " ".join(kept), dropped


def _repair_answer(cmd: list[str], question: str, state: str,
                   claims: list[dict], conflicts: list[dict],
                   effort_flag: str | None = None,
                   on_event=None, cancel=None) -> tuple[str | None, int]:
    """검증된 근거로 자연스러운 답을 다시 쓰고 **코드로** 근거 밖 수치를 걸러낸다.

    반환 (답변|None, 쓴 콜 수). 콜은 1회다 — 종전 2회(재작성+재검증)에서 줄었다.
    사유는 위 _grounded 주석. 버린 문장 수는 `last_dropped` 에 남는다 —
    **이번 호출 것**이어야 하므로 들어오자마자 0 으로 되돌린다(diagnose_thread
    에서 같은 자리를 스윕으로 잡았다: 실패로 빠져나가면 직전 호출의 숫자가 남아
    다음 화면이 남의 값을 보고한다)."""
    _repair_answer.last_dropped = 0
    evidence = json.dumps(
        [{"text": c["text"], "date": c["sent_on"][:10], "quote": c["quote"]}
         for c in claims]
        + [{"text": c["value"], "date": c["sent_on"][:10], "quote": c["quote"]}
           for c in conflicts],
        ensure_ascii=False,
    )
    try:
        data = review._parse_json_obj(review.ai_run(
            cmd, REPAIR.format(question=question, state=state, evidence=evidence),
            timeout=240, retries=1, system_prompt=ANALYSIS_SYSTEM,
            json_schema=_REPAIR_SCHEMA, effort="high", effort_flag=effort_flag,
            on_event=on_event, cancel=cancel,
        )) or {}
    except review.AIError:
        return None, 1
    answer = str(data.get("answer") or "").strip()[:2000]
    if not answer:
        return None, 1
    answer, dropped = _grounded(answer, claims, conflicts)
    _repair_answer.last_dropped = dropped   # 관측값 — 호출 직후에만 유효
    return (answer or None), 1


def cache_key(store: Store, question: str, parent_id: int | None = None,
              scope: str = "") -> str:
    """캐시 키 — 분석 버전 + 질문 + 기준선(MAX rowid). 새 메일이면 자연 무효화된다.
    추가 질문은 부모까지, 인물 브리핑은 대상 주소까지 넣어 서로 안 섞이게."""
    key = f"v{ASK_FEATURE_VERSION}:{_norm_ws(question or '')[:200]}@{store.ask_basis()}"
    if scope:
        key += f"~{scope}"
    return key + (f"#{int(parent_id)}" if parent_id else "")


def cached(store: Store, question: str, parent_id: int | None = None,
           scope: str = "") -> dict | None:
    """저장된 답이 있으면 그대로 — AI 호출 없이(웹이 즉시 렌더할 때 쓴다)."""
    row = store.ask_get(cache_key(store, question, parent_id, scope))
    if not row:
        return None
    try:
        res = json.loads(row["result_json"])
    except (ValueError, TypeError):
        return None
    res["cached"] = True
    res["id"] = row["id"]
    return res


def _hidden_claim_mids(store: Store, parent: dict | None,
                       deny: frozenset) -> frozenset:
    """이전 답의 근거 중 **지금** 숨긴 스레드에 속한 메일 번호.

    답을 만든 뒤에 숨긴 스레드라도, 이어 묻기는 새 AI 호출이다 — 그 인용을 다시
    실으면 숨긴 원문이 프롬프트로 되돌아간다(_read 가 read_ids 승계를 막는 것과
    같은 이유). deny 는 ask 가 계산한 것을 그대로 받는다(allow_tids 예외 포함)."""
    if not parent or not deny:
        return frozenset()
    mids = []
    for c in parent.get("claims") or []:
        try:
            mids.append(int(c.get("mid")))
        except (TypeError, ValueError, AttributeError):
            continue
    if not mids:
        return frozenset()
    return frozenset(int(m["id"]) for m in store.messages_by_ids(mids)
                     if m["thread_id"] in deny)


def _prev_block(parent: dict | None,
                hidden_mids: frozenset = frozenset()) -> str:
    """추가 질문용 — 이전 문답을 프롬프트에 실어 같은 조사를 반복하지 않게.

    hidden_mids 의 근거는 뺀다(_hidden_claim_mids). 이전 **답변 문장**은 그대로
    싣는다 — 숨기기 전에 만든 산출물은 소급해 고치지 않는다는 한계 그대로이고,
    그것까지 빼면 이어 묻기가 무엇에 이어지는지 잃는다."""
    if not parent:
        return ""
    claims = parent.get("claims") or []
    if hidden_mids:
        claims = [c for c in claims
                  if not (str(c.get("mid", "")).isdigit()
                          and int(c["mid"]) in hidden_mids)]
    ev = "\n".join(f"  - {c['text']} 「{c['quote']}」 [#{c['mid']}]"
                   for c in claims[:8])
    return (f"\n[이전 질문] {parent.get('question', '')}\n"
            f"[이전 답변({parent.get('state', '')})] {parent.get('answer', '')}\n"
            + (f"[이전 근거]\n{ev}\n" if ev else "")
            + "이번 질문은 위 답변에 이어지는 **추가 질문**이다. 이미 확인된 것은 다시\n"
              "찾지 말고, 새로 물은 부분을 채우는 데 집중하라.\n")


# 노트·지식 고르기는 질문 낱말이 본문에 글자 그대로 있는지 보는 것이라, 한국어
# 조사와 붙여 쓰기에 약했다(2026-10-25 실측: "취약점공개일정 어떻게 잡나?" 가
# '보안 취약점 고객 공개 일정은 …' 지식과 겹침 0 — 안 실렸다). 형태소 분석기는
# 표준 라이브러리 밖이라 두 가지 결정론 보정만 둔다. 겹침 0 이면 안 싣는 규칙은
# 그대로다 — 비슷하지만 무관한 문맥은 답을 오히려 흐린다.
_JOSA = ("에서는", "으로는", "에게는", "까지는", "부터는",
         "에서", "으로", "에게", "한테", "까지", "부터", "에는", "과는", "와는",
         "은", "는", "이", "가", "을", "를", "에", "로", "와", "과", "도", "의", "만")
_HANGUL_ONLY_RX = re.compile(r"[가-힣]+")


def _query_tokens(question: str) -> set[str]:
    """질문을 대조용 낱말로 — 2자 이상, 소문자."""
    return {t for t in re.split(r"[^0-9A-Za-z가-힣]+", (question or "").lower())
            if len(t) >= 2}


def _token_hits(tok: str, hay: str) -> bool:
    """낱말 하나가 본문(소문자)에 걸리나.

    ① 글자 그대로 ② 끝의 조사를 떼고("일정은"→"일정", 남는 말이 2자 이상일
    때만 — "회의"의 '의' 를 떼지 않게) ③ 한글만 4자 이상이면 붙여 쓴 말로 보고
    2글자 조각의 절반 이상(최소 2개)이 걸리면 맞음("취약점공개일정"→취약·약점·
    공개·일정). '요'처럼 문장 끝 어미는 떼지 않는다 — "하나요"가 "하나"가 되면
    아무 본문에나 걸린다."""
    if tok in hay:
        return True
    if len(tok) >= 3:
        for j in _JOSA:
            if tok.endswith(j) and len(tok) - len(j) >= 2:
                if tok[:-len(j)] in hay:
                    return True
                break
    if len(tok) >= 4 and _HANGUL_ONLY_RX.fullmatch(tok):
        grams = {tok[i:i + 2] for i in range(len(tok) - 1)}
        hit = sum(1 for g in grams if g in hay)
        if hit >= 2 and hit * 2 >= len(grams):
            return True
    return False


def _match_score(toks: set[str], hay: str) -> int:
    """질문 낱말 중 본문에 걸린 개수 — 노트·지식 선정의 유일한 점수."""
    return sum(1 for t in toks if _token_hits(t, hay))


def _knowledge_age(store: Store, r) -> str:
    """지식 한 줄 꼬리 — ' (저장 2026-09-03 · 근거 스레드에 그 뒤 새 메일 4통)'.

    모델이 지식의 나이를 모르면 오래된 결론을 지금 것처럼 쓴다. 근거 스레드가
    그 뒤 더 움직였으면 결론이 바뀌었을 수 있다는 신호를 같이 준다(0통이면 생략).
    저장일을 모르는 파일(frontmatter 없음)이면 꼬리를 달지 않는다."""
    saved = (r["saved"] or "") if "saved" in r.keys() else ""
    if not saved:
        return ""
    tids = [t for t in (r["threads"] or "").split(";") if t.strip().isdigit()]
    n = store.count_thread_msgs_after(tids, saved) if tids else 0
    return f" (저장 {saved}" + (f" · 근거 스레드에 그 뒤 새 메일 {n}통)" if n else ")")


def rules_block(cfg: Config) -> str:
    """사용자 지침(ai-rules.md) 블록 — 분석·현안 브리핑·프로필이 같은 라벨로 싣는다."""
    rules = cfg.ai_rules_text()
    return f"\n[사용자 지침 — 우선 적용]\n{rules}\n" if rules else ""


def memory_for_threads(store: Store, cfg: Config, tids, query: str,
                       deny: frozenset, notes_top: int | None = None,
                       memos: bool = False) -> str:
    """현안 브리핑(스레드·인물)에 싣는 문맥 — 내 노트 · 지식 · 사용자 지침.

    종전(~2026-10-24)에는 이 셋이 분석(ask)에만 실려, 사람이 스레드에 적어 둔
    판단과 ai-rules.md 의 사내 용어가 정작 현안 브리핑과 인물 화면에는 닿지
    않았다. 같은 블록 함수를 그대로 쓴다 — 라벨·'인용 금지' 계약이 하나여야
    모델이 같은 것으로 읽는다.

    - 노트: 이 스레드들(tids)의 노트만. 다른 스레드 노트를 낱말로 끌어오지 않는다
      (브리핑은 질문이 아니라 사안 하나를 본다). notes_top 이면 최근 것부터 그만큼.
    - 지식: 이 스레드들에서 나온 지식 먼저, 남는 자리는 query(스레드 제목) 낱말 겹침.
    - 메모: memos=True 일 때만, query 낱말이 겹치는 것. **스레드 현안 브리핑만 켠다**
      — 인물 브리핑에는 싣지 않기로 했다(2026-11-18 사용자 확정: 굳이 지금 넣을
      필요가 없다. 인물 브리핑은 query 가 비어 있어 고를 기준도 없다).
    - 지침: rules_block 그대로.

    AI 호출 0. 색인은 파일을 따라가므로 조회 전에 한 번 맞춘다(엔진과 같은 순서).
    인용 검증은 메일 본문만 대조하므로 여기 문장을 근거로 달면 검증에서 떨어진다."""
    from . import knowledge as knowledge_mod
    from . import notes as notes_mod
    notes_mod.reindex(cfg, store)
    knowledge_mod.reindex(cfg, store)
    allow = {int(t) for t in tids}
    memory = _notes_block(store, "", deny, allow, allow_top=notes_top)
    memory += _knowledge_block(store, query, deny, link=allow)
    if memos:
        from . import memo as memo_mod
        memo_mod.reindex(cfg, store)
        memory += _memo_block(store, query)
    return memory + rules_block(cfg)


def _notes_block(store: Store, question: str, deny: frozenset,
                 allow: set | None = None, allow_top: int | None = None) -> str:
    """내 노트(vault/notes 색인) 중 관련분 — 문맥 전용 블록('' 이면 생략).

    노트는 사람이 스레드에 직접 남긴 판단이라 이 앱에서 가장 비싼 자산이다
    (2026-08-11). 선정은 결정론(AI 콜 0): 직접 지목
    (allow — 메일 분석·쟁점 분석) 스레드의 노트는 무조건 싣고, 나머지는 질문
    토큰과 본문 겹침 순 상위 ASK_NOTES_TOP. 겹침 0이면 안 싣는다 — 무관한
    노트는 소음이다. 숨긴 스레드 것은 제외(allow 예외는 deny 가 이미 반영).

    '인용 금지'의 강제는 코드가 한다 — 노트는 정독 본문이 아니라 노트 문장을
    인용해도 검증(_quote_ok)에서 떨어진다.

    allow_top 은 직접 지목 노트의 상한이다(기본 없음). 인물 현안 브리핑처럼
    지목 스레드가 여럿이면 최근 것부터 이만큼만 싣는다(2026-10-25)."""
    rows = store.notes_all()
    if not rows:
        return ""
    allow = allow or set()
    picked, seen = [], set()
    for r in rows:                              # mtime 내림차순 — 최근 것부터
        if r["thread_id"] in allow and (r["content"] or "").strip():
            if allow_top is not None and len(picked) >= allow_top:
                break
            picked.append(r)
            seen.add(r["thread_id"])
    toks = _query_tokens(question)
    scored = []
    for r in rows:
        if r["thread_id"] in seen or r["thread_id"] in deny:
            continue
        hay = f"{r['content']} {r['norm_subject'] or ''}".lower()
        n = _match_score(toks, hay)
        if n and (r["content"] or "").strip():
            scored.append((n, r["mtime"], r))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    picked += [r for _, _, r in scored[:max(0, ASK_NOTES_TOP - len(picked))]]
    if not picked:
        return ""
    lines = "\n".join(
        "- [#%d] %s\n%s" % (
            r["thread_id"], r["norm_subject"] or "",
            _note_for_prompt(r["content"])[:ASK_NOTE_CHARS])
        for r in picked)
    return ("\n[내 노트 — 사용자가 스레드에 직접 쓴 기록. 문맥 전용, 인용 금지"
            " — 모든 인용 근거는 정독 본문에서만]\n" + lines + "\n")


def _knowledge_block(store: Store, question: str, deny: frozenset,
                     link: set | None = None) -> str:
    """승인된 지식(vault/knowledge 색인) 중 관련분 — 문맥 전용 블록.

    지식은 사람이 [지식으로 저장]을 눌러 확정한 조직 노하우라 노트와 같은 급의
    자산이다(2026-08-14). 선정은 같은 결정론(AI 콜 0): 질문 토큰과
    제목·본문 겹침 순 상위 ASK_KNOWLEDGE_TOP, 겹침 0이면 블록 생략.
    참조 스레드가 전부 숨김이면 뺀다(CLAUDE.md 3 — 재료 조립 전에 거른다).

    '인용 금지'의 강제는 코드가 한다 — 지식 문장은 정독 본문이 아니라 인용해도
    검증(_quote_ok)에서 떨어진다. 노트와 같은 계약.

    link 는 '이 스레드들에서 나온 지식'이다(2026-10-25 — 현안 브리핑). 근거
    스레드가 겹치면 낱말 겹침과 무관하게 먼저 싣는다: 그 사안에서 사람이 남기기로
    고른 판단이라 제목 낱말이 안 겹쳐도 관련이 확실하다. 상한은 같은 TOP 이다."""
    rows = store.knowledge_all()
    if not rows:
        return ""
    from . import knowledge as knowledge_mod
    # 대체된 지식은 싣지 않는다(2026-10-25) — 뒤집힌 결론이 새 결론과 같은
    # 무게로 실리면, 새 정보가 같이 있어도 모델이 옛것에 끌린다. 파일은 남아
    # 지식 탭에서 이력으로 보인다.
    gone = knowledge_mod.superseded_stems(rows)
    link = link or set()
    toks = _query_tokens(question)
    linked, scored = [], []
    for r in rows:
        if Path(r["path"]).stem in gone:
            continue
        tids = [int(t) for t in (r["threads"] or "").split(";")
                if t.strip().isdigit()]
        if tids and all(t in deny for t in tids):
            continue
        if not (r["content"] or r["title"]):
            continue
        if link and set(tids) & link:
            linked.append(r)                    # knowledge_all 은 mtime 내림차순
            continue
        hay = f"{r['title']} {r['content']}".lower()
        n = _match_score(toks, hay)
        if n:
            scored.append((n, r["mtime"], r))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    picked = (linked + [r for _, _, r in scored])[:ASK_KNOWLEDGE_TOP]
    if not picked:
        return ""
    lines = "\n".join(
        f"- {r['title']}{_knowledge_age(store, r)}\n"
        f"{(r['content'] or '')[:ASK_KNOWLEDGE_CHARS]}"
        for r in picked)
    return ("\n[지식 — 사용자가 승인해 저장한 조직 노하우. 문맥 전용, 인용 금지"
            " — 모든 인용 근거는 정독 본문에서만]\n" + lines + "\n")


def _memo_for_prompt(content: str, limit: int = ASK_MEMO_CHARS) -> str:
    """메모 글 → 프롬프트용 여러 줄. 제목 줄과 `기한:` 줄은 머리 줄이 따로 말하므로
    뺀다. 길면 **앞과 뒤를 반씩** 싣는다 — 할 일 메모는 아래로 덧붙여 가는 글이라
    처음 적은 사정은 앞에, 가장 새 경과는 끝에 있다. 가운데는 `…(중략)…`."""
    from . import memo as memo_mod
    lines, seen_title = [], False
    for ln in (content or "").splitlines():
        s_ = " ".join(ln.split())
        if not s_:
            continue
        if not seen_title:
            seen_title = True
            continue
        if memo_mod._DUE_RX.match(ln):
            continue
        lines.append("  " + s_[:limit])
    if sum(len(ln) + 1 for ln in lines) <= limit:
        return "\n".join(lines)
    half = limit // 2
    head, tail, n = [], [], 0
    for ln in lines:
        if n + len(ln) + 1 > half:
            break
        head.append(ln)
        n += len(ln) + 1
    n = 0
    for ln in reversed(lines[len(head):]):
        if n + len(ln) + 1 > half:
            break
        tail.insert(0, ln)
        n += len(ln) + 1
    return "\n".join(head + ["  …(중략)…"] + tail)


def _memo_block(store: Store, question: str) -> str:
    """내 메모(vault/memo 색인) 중 관련분 — 문맥 전용 블록('' 이면 생략).

    메모는 메일에 묶이지 않는 내 기록이다: 구두로 정한 것, 누가 한 말, 할 일의
    경과처럼 **메일에 없는 사정**이 여기 있다. 지식과 같은 쓰임이되 쓰는 길이
    가볍다(승인 절차 없이 사람이 바로 적는다).

    선정은 노트·지식과 같은 결정론(AI 콜 0): 질문 낱말과 제목·본문 겹침 순 상위
    ASK_MEMO_TOP, 겹침 0이면 싣지 않는다. 종류(할 일·참고·끝남)로 거르지 않는다 —
    끝낸 할 일에도 '언제 받았다' 같은 사실이 남는다. 대신 종류·기한·고친 날을 머리
    줄에 적어 모델이 낡았는지 판단하게 한다. 숨김 필터가 없다(스레드에 안 묶인다).

    **1단계에서는 근거가 아니라 문맥이다.** 메모 문장은 정독 본문이 아니라서 인용해도
    검증(_quote_ok)에서 떨어진다 — 노트·지식과 같은 계약."""
    rows = store.memo_rows()
    if not rows:
        return ""
    from . import memo as memo_mod
    toks = _query_tokens(question)
    scored = []
    for r in rows:
        if not (r["content"] or "").strip():
            continue
        n = _match_score(toks, (r["content"] or "").lower())
        if n:
            scored.append((n, r["mtime"], r))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    picked = [r for _, _, r in scored[:ASK_MEMO_TOP]]
    if not picked:
        return ""
    out = []
    for r in picked:
        tags = [memo_mod.KINDS.get(r["kind"], "참고")]
        if r["kind"] == "todo" and r["due"]:
            tags.append(f"기한 {r['due']}")
        tags.append("고침 " + datetime.fromtimestamp(r["mtime"]).strftime("%Y-%m-%d"))
        no = f"[#{r['no']}] " if r["no"] else ""
        body = _memo_for_prompt(r["content"])
        out.append(f"- {no}{r['title']} ({' · '.join(tags)})"
                   + (f"\n{body}" if body else ""))
    return ("\n[내 메모 — 사용자가 직접 적은 기록·할 일. 메일에 없는 사정(구두 결정 등)이"
            " 있을 수 있고 낡았을 수도 있다(고친 날을 보라). 문맥 전용, 인용 금지"
            " — 모든 인용 근거는 정독 본문에서만]\n" + "\n".join(out) + "\n")


def context_text(store: Store, cfg: Config, question: str) -> str:
    """`ask --context` — 엔진이 이 질문에 실을 결정론 문맥을 **같은 함수**로 보여 준다.

    왜 있는가: `/mail-research` 는 엔진을 거치지 않고 세션이 직접 분석하는데,
    그러면서 엔진이 매 호출마다 읽어 주던 셋(사용자 지침 · 내 노트 · 지식)을
    통째로 놓쳤다(2026-08-21). 노트·지식은 사람이 직접 쓴 판단이라 가장 비싼
    재료다. 에이전트가 파일을 직접 찾게 하면 홈 해석(MAILKB_HOME)·주석 제거·
    숨김 제외를 각자 흉내 내야 하므로, 엔진과 글자까지 같은 것을 명령으로 낸다.

    AI 호출 0. 재색인(notes/knowledge reindex)은 엔진과 똑같이 돌린다 — 방금
    고친 노트가 옛 내용으로 나오는 조용한 불일치를 막기 위해서다(색인은 파일의
    미러라 쓰기라 해도 되돌릴 수 없는 것이 없다). 비어 있으면 침묵하지 않고
    **왜 비었는지**(경로·색인 건수)를 말한다 — 그게 `<home>` 혼란의 실제 해법이다.
    """
    from . import knowledge as knowledge_mod
    from . import memo as memo_mod
    from . import notes as notes_mod
    notes_mod.reindex(cfg, store)
    knowledge_mod.reindex(cfg, store)
    memo_mod.reindex(cfg, store)
    deny = store.hidden_thread_ids()
    q = (question or "").strip()
    out: list[str] = []

    rules = cfg.ai_rules_text()
    if rules:
        out.append("[사용자 지침 — 우선 적용]\n" + rules)
        full = len(cfg.ai_rules_text(limit=None))        # 같은 함수, 상한만 없이
        if full > len(rules):
            out.append(f"(지침 {full:,}자 — 엔진은 앞 {len(rules):,}자만 싣는다)")
    else:
        out.append(f"[사용자 지침]  없음 — {cfg.home / 'ai-rules.md'} 에 쓰면 실린다")

    # 안내에 쓰는 건수는 **보이는 것만** 센다 — 숨긴 스레드의 노트를 세어 놓고
    # "겹치는 말이 없다"고 하면 실제 이유(숨김 제외)를 가린다.
    n_notes = sum(1 for r in store.notes_all() if r["thread_id"] not in deny)
    n_know = 0
    for r in store.knowledge_all():
        tids = [int(t) for t in (r["threads"] or "").split(";") if t.strip()]
        if not (tids and all(t in deny for t in tids)):
            n_know += 1
    n_memo = len(store.memo_rows())
    if q:
        notes = _notes_block(store, q, deny).strip()
        know = _knowledge_block(store, q, deny).strip()
        why_n = "노트 없음" if not n_notes else f"색인 {n_notes}건 — 질문과 겹치는 말이 없다"
        why_k = "지식 없음" if not n_know else f"색인 {n_know}건 — 질문과 겹치는 말이 없다"
        out.append(notes or f"[내 노트]  관련 0건 ({why_n})")
        out.append(know or f"[지식]  관련 0건 ({why_k})")
        memos = _memo_block(store, q).strip()
        why_m = ("메모 없음" if not n_memo
                 else f"색인 {n_memo}건 — 질문과 겹치는 말이 없다")
        out.append(memos or f"[내 메모]  관련 0건 ({why_m})")
    else:
        out.append(f"[내 노트]  색인 {n_notes}건 · [지식]  색인 {n_know}건 · "
                   f"[내 메모]  색인 {n_memo}건 — "
                   "질문을 주면 관련분을 고른다: ask --context '<질문>'")
    return "\n\n".join(out)


def _note_for_prompt(content: str) -> str:
    """노트 본문 → 프롬프트용 여러 줄.

    _norm_ws(공백 **제거**)를 쓰면 안 된다 — 그건 인용 대조용이라 한글 문장이
    '온디바이스캐시전략은보류다'로 뭉쳐 모델이 읽기 어렵고 토큰만 낭비한다
    (2026-08-11 프롬프트 실측에서 발견). 줄 구조는 살리되 빈 줄과 템플릿의
    안 채운 불릿('- ')만 걷어낸다 — 안 쓴 항목을 실으면 '비어 있음'을 사실로
    오해할 여지가 생긴다."""
    out = []
    for ln in (content or "").splitlines():
        s = " ".join(ln.split())
        if not s or s.strip("-*# ") == "":
            continue
        out.append("  " + s)
    return "\n".join(out)


def ask(store: Store, cfg: Config, question: str, backend: str | None = None,
        use_cache: bool = True, progress=None, today: str | None = None,
        parent_id: int | None = None, seed_ids: list | None = None,
        scope_key: str = "", guide: str = "", lock_scope: bool = True,
        seed_noise: bool = False, allow_tids: set | None = None,
        on_event=None, cancel=None, scope_ids: list | None = None,
        scope_what: str = "") -> dict:
    """질문 → {state, answer, claims, conflicts, leads, scope}. AIError 는 올린다.

    parent_id 를 주면 그 답변에 이어지는 **추가 질문**이 된다 — 이전 문답과 그때
    정독한 본문을 물려받아 시작하므로 같은 검색을 반복하지 않는다.
    seed_ids 는 조사 범위를 결정론으로 미리 채운다(인물 브리핑 — 검색 DSL 에 OR 가
    없어 from:/to: 조합을 모델에 맡기는 것보다 확실하다). lock_scope=False 면
    seed 는 출발점일 뿐 반전 검색이 범위 밖으로 확장할 수 있다(메일 분석 —
    그 메일에서 시작해 관련 스레드로 넓혀야 한다). guide 는 답변 형식 지시.
    잠긴 조사는 **라운드 루프의 검색도** 범위 안에서만 목록을 채운다 — 범위는
    scope_ids, 없으면 seed 다(seed 는 SEED_MAX 로 잘리므로 범위가 그보다 넓은
    호출부는 scope_ids 로 전부를 준다: 긴 스레드의 가운데, 인물이 낀 스레드의 남은
    메일). scope_what 은 그 범위를 모델에게 한마디로 알리는 말이다.
    호출부(CLI·웹)가 AIError 를 잡아 일반 검색으로 폴백한다(#10).
    on_event/cancel 은 ai_run 스트리밍 계약 그대로(진행 이벤트·취소).
    AICancelled 는 잡지 않고 올린다 — 취소는 폴백 대상이 아니다.

    숨긴 스레드는 조사 재료에서 제외된다(검색·seed·정독·스레드 전개 전부).
    allow_tids 는 그 예외 — 사용자가 **직접 지목한** 스레드(메일 분석)는 숨김을
    무시하고 조사한다. 명시 의도가 '조용히'보다 우선하기 때문이다.
    """
    q = (question or "").strip()
    if not q:
        raise review.AIError("질문이 비어 있습니다")
    day = today or date.today().isoformat()
    name = backend or cfg.ai_ask_backend   # CLI --backend 는 이번 실행만 덮어쓴다
    cmd = cfg.ai_cmd(name)                 # 미설정이면 SystemExit — 호출부가 처리
    eflag = cfg.ai_effort_flag(name)       # 선언된 백엔드만 --effort 류를 받는다
    # 한 콜 입력 상한(자) — 사용자는 토큰으로 말하고 코드가 자수로 바꾼다.
    max_tok = max(0, int(cfg.opt("ai", "ask_max_input_tokens",
                                 default=ASK_MAX_INPUT_TOKENS)))
    cpt = float(cfg.opt("ai", "chars_per_token", default=CHARS_PER_TOKEN)) or 1.0
    budget = int(max_tok * cpt)
    step_budget = int(budget * _ROUND_SHARE)

    # 실모델 포착 — 스트리밍 init 이벤트가 알려주는 실제 모델 ID 를 scope 에
    # 남긴다. 백엔드 '이름'(opus 등)은 움직이는 별칭이라 몇 달 뒤 같은 이름이
    # 다른 모델을 가리킬 수 있다 — 기록은 실값으로.
    seen_model = {"v": ""}
    if on_event is not None:
        _outer_event = on_event

        def on_event(info):                # noqa: F811 — 의도된 래핑
            if info.get("ev") == "model" and info.get("model"):
                seen_model["v"] = str(info["model"])
            _outer_event(info)

    parent = None
    if parent_id:
        row = store.ask_by_id(parent_id)
        if row:
            try:
                parent = json.loads(row["result_json"])
            except (ValueError, TypeError):
                parent = None

    key = cache_key(store, q, parent_id, scope_key)
    if use_cache:
        hit = cached(store, q, parent_id, scope_key)
        if hit:
            return hit

    # 숨긴 스레드 거름망 — 질의당 1회 계산해 모든 수집 함수에 전달한다.
    # allow_tids(직접 지목)만 예외로 뺀다.
    deny = store.hidden_thread_ids()
    if allow_tids:
        deny = deny - {int(t) for t in allow_tids}
    # 이전 문답 — 답을 만든 뒤 숨긴 스레드의 인용은 다시 싣지 않는다.
    prev = _prev_block(parent, _hidden_claim_mids(store, parent, deny))

    # 잠긴 범위 — 라운드 루프의 검색이 이 밖의 메일을 훑기 목록에 올리지 못한다.
    # 종전에는 잠금이 마지막 반전 검색에만 걸려 모델이 고른 질의가 메일함 전체를
    # 훑었고, 쟁점 분석·인물 브리핑이 범위 밖 메일을 읽어 인용할 수 있었다(인용
    # 대조는 '정독한 본문에 있는가'만 봐서 못 잡는다). 반전 검색의 범위(아래
    # fixed_scope = seed)는 그대로 둔다.
    loop_scope = None
    if seed_ids and lock_scope:
        loop_scope = {int(i) for i in seed_ids}
        if scope_ids is not None:
            loop_scope |= {int(i) for i in scope_ids}

    # 프롬프트 상단의 고정 문맥 — 지식(승인 암묵지)·내 노트 + 사용자 지침.
    # 조사·답변 콜에만 싣는다. 검증(VERIFY)·재작성(REPAIR)에는 넣지 않는다:
    # 검증기의 "외부 지식과 상식은 쓰지 않는다" 계약을 문맥 주입이 흔들면 안 된다.
    # 색인은 파일을 따라가므로 조회 전에 한 번 맞춘다.
    from . import knowledge as knowledge_mod
    from . import memo as memo_mod
    from . import notes as notes_mod
    notes_mod.reindex(cfg, store)
    knowledge_mod.reindex(cfg, store)
    memo_mod.reindex(cfg, store)
    memory = _notes_block(store, q, deny, allow_tids)
    memory += _knowledge_block(store, q, deny)
    memory += _memo_block(store, q)        # 내 메모 — 1단계는 문맥(인용 근거 아님)
    rules = rules_block(cfg)

    hits: dict[int, dict] = {}
    read: dict[int, dict] = {}
    queries: list[str] = []
    calls = 0
    if parent:                             # 이전 조사 승계 — 본문 재정독·질의 중복 방지
        queries = list(parent.get("scope", {}).get("queries") or [])
        inherited = [int(i) for i in
                     (parent.get("scope", {}).get("read_ids") or [])][:MAX_BODIES]
        if inherited:
            _read(store, inherited, hits, read, limit=MAX_BODIES, deny=deny)
    if seed_ids:                           # 범위 고정(인물 브리핑) — 훑기 목록을 미리 채움
        _seed(store, cfg, [int(i) for i in seed_ids], hits,
              include_noise=seed_noise, deny=deny)
    elif q:
        # 모델의 첫 행동 전에 원 질문으로 넓게 훑는다. 표현이 충분히 구체적인 질문은
        # 첫 콜부터 실제 후보를 보고 read를 고를 수 있다. 결과 0이면 기록하지 않는다.
        seed_query = re.sub(r"[?？!！]+", " ", q).strip()
        if seed_query and _search(store, cfg, seed_query, hits, deny=deny):
            queries.append(seed_query)

    for rnd in range(1, MAX_ROUNDS + 1):
        if calls >= MAX_CALLS - 1:         # 답변 콜 1회분은 남긴다
            break
        totals = _thread_totals(store, read)
        step_prompt = _fit(lambda per: STEP.format(
            question=q, today=day, dsl=_DSL, previous=prev,
            memory=memory, rules=rules,
            scope=(_SCOPE_NOTE.format(what=scope_what or "처음 목록에 오른 메일들")
                   if loop_scope is not None else ""),
            queries="\n".join(f"- {x}" for x in queries) or "(없음)",
            hits=_fmt_hits(hits),
            read=_fmt_read(read, per, totals),
            round=rnd, max_rounds=MAX_ROUNDS,
            nread=len(read), max_bodies=MAX_BODIES,
            read_per_round=READ_PER_ROUND), step_budget)
        if progress:
            # 콜 하나가 수 분까지 갈 수 있어 콜 번호·입력 크기를 함께 싣는다 —
            # 경과초(#ask-elapsed)는 클라이언트가 세므로 여기선 정적 정보만.
            progress(f"조사 {rnd}라운드 — 검색 {len(queries)}회 · 정독 {len(read)}통"
                     f" · 콜 {calls + 1}/{MAX_CALLS}"
                     f" · 송신 {review.fmt_bytes(len(step_prompt.encode('utf-8')))}")
        step = review._parse_json_obj(review.ai_run(
            cmd, step_prompt,
            timeout=240, retries=1, system_prompt=ANALYSIS_SYSTEM,
            json_schema=_STEP_SCHEMA, effort="high", effort_flag=eflag,
            on_event=on_event, cancel=cancel)) or {}
        calls += 1
        action = str(step.get("action") or "").strip()

        if action == "search":
            fresh = [str(x).strip() for x in (step.get("queries") or [])
                     if str(x).strip() and str(x).strip() not in queries]
            if not fresh:
                break                      # 새 질의가 없으면 더 볼 게 없다
            for query in fresh[:3]:
                queries.append(query)
                _search(store, cfg, query, hits, deny=deny,
                        allowed_ids=loop_scope)
            continue
        if action == "read":
            ids = [int(x) for x in (step.get("ids") or [])
                   if str(x).isdigit() and int(x) in hits]
            if not ids or len(read) >= MAX_BODIES:
                break
            if _read(store, ids, hits, read, deny=deny) == 0:
                break
            continue
        break                              # answer 또는 알 수 없는 값 → 답변 단계로

    if progress:
        progress("변경·취소 근거 확인 중…")
    fixed_scope = ({int(i) for i in seed_ids}
                   if seed_ids and lock_scope else None)
    counter_queries = _counter_search(
        store, cfg, q, queries, hits, read, allowed_ids=fixed_scope, deny=deny)

    totals = _thread_totals(store, read)
    answer_prompt = _fit(lambda per: ANSWER.format(
        question=q, today=day, span=_evidence_span(read), previous=prev,
        memory=memory, rules=rules, guide=guide, hits=_fmt_hits(hits),
        read=_fmt_read(read, per, totals)), budget)
    if progress:
        progress(f"답변 작성 중 · 콜 {calls + 1}/{MAX_CALLS} · 송신 "
                 f"{review.fmt_bytes(len(answer_prompt.encode('utf-8')))}")
    res = review._parse_json_obj(review.ai_run(
        cmd, answer_prompt,
        timeout=240, retries=1, system_prompt=ANALYSIS_SYSTEM,
        json_schema=_ANSWER_SCHEMA, effort="high", effort_flag=eflag,
        on_event=on_event, cancel=cancel)) or {}
    calls += 1

    answer = str(res.get("answer") or "").strip()[:2000]
    headline = str(res.get("headline") or "").strip()[:120]
    pad = max(0, int(cfg.opt("ai", "quote_context_chars", default=QUOTE_CONTEXT)))
    claims = _verify(res.get("claims"), read, pad=pad)
    conflicts = _verify(res.get("conflicts"), read, keys=("label", "value"), pad=pad)
    # 열린 것 — claims 와 같은 인용 검증을 탄다(추론만으로 올라오지 못하게)
    open_items = _verify(res.get("open"), read, pad=pad)
    for c in claims:                       # role 관용 파싱 — 없거나 이상하면 배경
        c["role"] = c.get("role") if c.get("role") in _ROLES else "배경"
    conflicts.sort(key=lambda c: (c.get("sent_on") or "", c.get("mid") or 0))
    raw_n = len(res.get("claims") or []) + len(res.get("conflicts") or [])
    exact_n = len(claims) + len(conflicts)
    if exact_n:
        if progress:
            progress("주장과 인용 대조 중…")
        claims, conflicts, answer_supported, semantic_checked = _semantic_verify(
            cmd, q, answer, claims, conflicts, effort_flag=eflag,
            on_event=on_event, cancel=cancel,
        )
        calls += 1                         # 실패해도 백엔드는 불렀다 — 비용 표시는 정직하게
    else:
        answer_supported = semantic_checked = False
    dropped = raw_n - len(claims) - len(conflicts)

    leads = []
    known = {h["thread_id"] for h in hits.values()} | {
        m["thread_id"] for m in read.values()}
    for ld in (res.get("leads") or [])[:5]:
        try:
            tid = int(ld.get("tid"))
        except (TypeError, ValueError):
            continue
        if tid not in known:
            continue
        # 제목은 messages 에 있다(threads 테이블엔 subject 컬럼이 없음) — 첫 메일 기준
        row = store.db.execute(
            "SELECT subject FROM messages WHERE thread_id=? "
            "ORDER BY sent_on ASC, id ASC LIMIT 1", (tid,)).fetchone()
        leads.append({"thread_id": tid, "why": str(ld.get("why") or "").strip()[:120],
                      "subject": (row["subject"] if row else "") or ""})

    # 상태는 코드가 확정 — 강등만 한다(승격 없음).
    raw_state = str(res.get("state") or "").strip()
    state = raw_state
    if not claims and not conflicts:
        state = "근거 부족"
    elif state == "확인됨" and not claims:
        state = "근거 부족"
    elif state == "상충함" and len(conflicts) < 2:
        state = "확인됨" if claims else "근거 부족"
    elif state not in ("확인됨", "상충함", "근거 부족"):
        state = "근거 부족"
    needs_rewrite = (state != raw_state or (
        not answer_supported and (exact_n or state != "근거 부족")))
    if needs_rewrite:
        repaired = None
        if semantic_checked and (claims or conflicts) and calls + 1 <= MAX_CALLS:
            repaired, repair_calls = _repair_answer(
                cmd, q, state, claims, conflicts, effort_flag=eflag,
                on_event=on_event, cancel=cancel)
            calls += repair_calls
        answer = repaired or _safe_answer(state, claims, conflicts)

    # 근거 없는 결론은 내지 않는다 — headline 은 검증 통과 claim 이 있을 때만.
    # 상태가 근거 부족으로 강등됐으면 그 한 줄도 성립하지 않는다.
    if not claims or state == "근거 부족":
        headline = ""

    out = {
        "question": q, "state": state,
        "headline": headline,
        "answer": answer,
        "claims": claims, "conflicts": conflicts, "leads": leads,
        "open": open_items,
        # 재작성 전 원 답변(res)에서 꺼낸다 — answer 가 재작성·폴백으로 갈려도
        # 쟁점 골격은 살아남는다. claims 는 검증 통과분이라 근거 0 규칙이 걸린다.
        "issues": _clean_issues(res.get("issues"), claims),
        "parent_id": int(parent_id) if parent_id else None,
        "parent_question": (parent or {}).get("question") or "",
        "scope": {"queries": queries, "counter_queries": counter_queries,
                  "counter_count": len(counter_queries) + sum(
                      1 for query in queries
                      if any(term in query for term in COUNTER_TERMS)),
                  "counter_checked": bool(counter_queries or any(
                      any(term in query for term in COUNTER_TERMS)
                      for query in queries)),
                  "hits": len(hits) + len(read),
                  "read": len(read), "calls": calls, "dropped": dropped,
                  # 재작성본에서 코드 검증이 버린 문장 수(근거 밖 수량·날짜).
                  # 인용 탈락과 나란히 보인다 — 답이 짧아진 이유가 화면에 있어야 한다.
                  "trimmed": getattr(_repair_answer, "last_dropped", 0)
                  if needs_rewrite else 0,
                  "span": _evidence_span(read),
                  # 덜 본 스레드 — 모델이 아니라 코드만 정확히 아는 사실이라
                  # 여기서 세어 '기준' 줄에 싣는다
                  "partial": sorted(
                      f"#{t} {totals[t]}통 중 {n}통"
                      for t, n in _seen_counts(read).items()
                      if totals.get(t, 0) > n),
                  "semantic_checked": semantic_checked,
                  "backend": name,
                  "model": seen_model["v"],   # 스트리밍 아닐 땐 빈 문자열
                  # 추가 질문이 물려받을 정독 목록 — 같은 본문을 다시 안 읽는다
                  "read_ids": sorted(read.keys())},
        "cached": False,
    }
    try:
        store.ask_put(key, q, json.dumps(out, ensure_ascii=False), name)
        row = store.ask_get(key)
        if row:
            out["id"] = row["id"]          # 추가 질문·이력 링크가 가리킬 식별자
    except Exception:                      # 캐시 실패가 답변을 막지 않는다
        pass
    return out


BRIEF_MONTHS = 3
SEED_MAX = 60             # 브리핑 훑기 목록 상한(정독은 MAX_BODIES 가 제한)

# 인물 브리핑 — 답변 골격은 종전대로 두고 **시간 좌표만 더한다**(2026-08-18).
# `answer`·`headline` 의 모양을 가이드로 바꾸려 네 번 시도했으나 매번 사실 나열로
# 돌아왔다 — 상위 프롬프트가 두 필드를 이미 규정하고, 가이드는 그 아래 한 줄이라
# 힘이 모자란다. 형태를 바꾸려면 쟁점 분석의 issues[] 처럼 **일급 필드**가 있어야
# 한다(별도 과제). 반면 시간 좌표는 한 번에 먹었다: 6개월 창이라 3개월 전
# '회신 대기'가 현재형으로 읽히던 것이, '아직 유효한지 확인 필요'로 바뀌었다.
_BRIEF_GUIDE = """- 이 답변은 **인물 브리핑**이다. 다음 순서로 쓰라:
  ① 지금 걸려 있는 것(내 회신·결정을 기다리는 것) ② 진행 중인 일 ③ 이 사람의 일하는 방식.
  ①이 없으면 없다고 쓰라 — 지어내지 마라.
- {recency}
  **오래된 사실을 현재처럼 쓰지 마라.** 그 사이 회의·결정으로 끝났을 수 있는 것은
  단정하지 말고 '열린 것'에 "…이 아직 유효한지 확인 필요"로 보내라."""


# 받는 사람 칸에 이 주소가 **통째로** 들어 있는가 — 칸은 ';' 로 이은 주소 목록이다.
# 종전의 `LIKE '%주소%'` 는 부분일치라 kim@… 의 브리핑에 내가 skim@… 에게 보낸
# 메일이 섞였다(2026-12-12 독립 검토). 범위가 '그 사람이 낀 스레드 전체'로 넓어진
# 뒤로는 그 한 통이 남의 스레드를 통째로 끌고 들어온다. store.person_thread_ids 와
# 같은 식이다.
_ADDR_IN = "(';' || lower({col}) || ';') LIKE ?"


def person_message_ids(store: Store, cfg: Config, addr: str,
                       months: int = BRIEF_MONTHS,
                       today: str | None = None) -> list[int]:
    """그 사람과 주고받은 메일 id(최신순) — 그가 보낸 것 + 내가 그에게 보낸 것.

    검색 DSL 에 OR 가 없어 from:/to: 를 한 질의로 못 묶는다. 브리핑은 범위가
    처음부터 정해져 있으므로 검색 대신 여기서 결정론으로 모은다."""
    a = (addr or "").strip().lower()
    if not a:
        return []
    end = today or date.today().isoformat()
    since = store.db.execute(
        "SELECT date(?, ?)", (end, f"-{int(max(1, months)) * 30} days")
    ).fetchone()[0]
    like = f"%;{a};%"                      # 주소 **통째** 매치(_ADDR_IN 주석)
    rows = store.db.execute(
        """SELECT id FROM messages
           WHERE sent_on >= ? AND sent_on < date(?, '+1 day')
             AND ((is_sent=0 AND lower(sender_addr)=?)
                  OR (is_sent=1 AND (""" + _ADDR_IN.format(col="to_addrs") + """
                                     OR """ + _ADDR_IN.format(col="cc_addrs") + """)))
           ORDER BY sent_on DESC, id DESC LIMIT ?""",
        (since, end, a, like, like, SEED_MAX)).fetchall()
    return [r["id"] for r in rows]


def person_scope_ids(store: Store, cfg: Config, addr: str,
                     months: int = BRIEF_MONTHS,
                     today: str | None = None) -> list[int]:
    """인물 브리핑의 **잠금 범위** — 그 사람과 주고받은 메일이 든 스레드의 메일 전부.

    seed(person_message_ids — 최신 SEED_MAX 통)보다 넓다. 둘을 가르는 이유:
    ① 교신이 많은 사람의 그보다 오래된 메일도 범위 안이어야 검색으로 꺼낸다.
    ② **같은 스레드의 남의 회신**이 범위 안이어야 한다 — 그 사람이 요청하고
       제3자가 "종결합니다"라고 답한 스레드에서 그 회신을 못 읽으면, 이미 닫힌
       요청이 '지금 걸려 있는 것'에 오른다(조사 프롬프트도 `thread:번호` 로 나머지를
       읽으라고 시킨다). 그 사람이 끼지 않은 스레드는 여전히 범위 밖이다.
    창(months) 조건은 '그 사람과의 교신'에만 건다 — 스레드의 나머지는 날짜를 안 본다."""
    a = (addr or "").strip().lower()
    if not a:
        return []
    end = today or date.today().isoformat()
    since = store.db.execute(
        "SELECT date(?, ?)", (end, f"-{int(max(1, months)) * 30} days")
    ).fetchone()[0]
    like = f"%;{a};%"                      # 주소 **통째** 매치(_ADDR_IN 주석)
    rows = store.db.execute(
        """SELECT id FROM messages WHERE thread_id IN (
             SELECT DISTINCT thread_id FROM messages
             WHERE sent_on >= ? AND sent_on < date(?, '+1 day')
               AND ((is_sent=0 AND lower(sender_addr)=?)
                    OR (is_sent=1 AND (""" + _ADDR_IN.format(col="to_addrs") + """
                                       OR """ + _ADDR_IN.format(col="cc_addrs") + """))))""",
        (since, end, a, like, like)).fetchall()
    return [r["id"] for r in rows]


def _recency_line(store: Store, ids: list[int], today: str | None = None) -> str:
    """브리핑 재료의 시간 좌표 한 줄 — 마지막 교신일과 경과일.

    창이 6개월이라 **가장 최근 메일도 오래됐을 수 있다.** 그 사실을 모델이 모르면
    3개월 전 '회신 대기'를 현재형으로 쓴다(스레드 진단 1차에서 기각 12/21 이
    전부 그 종류였다). 결정론 값이라 모델 협조에 기대지 않는다.
    """
    rows = store.messages_by_ids(ids[:1])
    last = (rows[0]["sent_on"] or "")[:10] if rows else ""
    if not last:
        return "재료의 시점을 알 수 없다 — 오래된 사실을 현재처럼 쓰지 마라."
    try:
        gap = (date.fromisoformat(today or date.today().isoformat())
               - date.fromisoformat(last)).days
    except ValueError:
        return "재료의 시점을 알 수 없다 — 오래된 사실을 현재처럼 쓰지 마라."
    if gap <= 2:
        return f"마지막 교신은 {last}(오늘 기준 {gap}일 전)로 최신이다."
    return (f"**마지막 교신이 {last} 로 {gap}일 전이다.** 이 브리핑의 재료는 "
            f"그 시점까지이고, 그 뒤 상황은 메일에 없다.")


def brief_question(who: str, months: int = BRIEF_MONTHS) -> str:
    """인물 브리핑의 질문 — 캐시 키의 재료라 **여기 한 곳**에서만 만든다
    (mail_question·thread_question 과 같은 이유). `ask --context --person` 도
    이걸 써야 엔진이 실을 문맥과 같은 질문으로 고른다."""
    return f"{(who or '').strip()} · 최근 {months}개월 브리핑 — 내가 알아야 할 것"


def brief(store: Store, cfg: Config, addr: str, name: str = "",
          months: int = BRIEF_MONTHS, backend: str | None = None,
          use_cache: bool = True, progress=None,
          today: str | None = None, on_event=None, cancel=None) -> dict:
    """인물 브리핑 — 같은 조사 엔진에 인물 범위만 고정. 미팅 전 한 화면용."""
    who = (name or addr or "").strip()
    ids = person_message_ids(store, cfg, addr, months, today)
    if not ids:
        raise review.AIError(f"{who}와(과) 최근 {months}개월 교신 기록이 없습니다")
    q = brief_question(who, months)
    # 잠금 범위는 seed 보다 넓다 — 이 사람이 낀 스레드의 메일 전부(person_scope_ids).
    res = ask(store, cfg, q, backend=backend, use_cache=use_cache,
              progress=progress, today=today, seed_ids=ids,
              scope_key=(addr or "").strip().lower(),
              guide=_BRIEF_GUIDE.format(recency=_recency_line(store, ids, today)),
              on_event=on_event, cancel=cancel,
              scope_ids=person_scope_ids(store, cfg, addr, months, today),
              scope_what="이 사람과 주고받은 메일이 든 스레드들")
    res["person"] = {"addr": addr, "name": name, "months": months}
    return res


def mail_question(mid: int, subject: str) -> str:
    """메일 분석의 자동 질문 — 캐시 키의 재료라 **여기 한 곳**에서만 만든다.
    (웹 제출과 엔진이 각자 만들면 한쪽만 고쳐도 캐시가 갈라져 이중 이력이 된다.)"""
    subj = (subject or "(제목 없음)").strip()[:60]
    return f"메일 #{int(mid)} ({subj}) — 이 메일의 의미와 필요한 액션"


_MAIL_GUIDE = """- 이 답변은 **메일 하나의 분석**이다. 다음 순서로 쓰라:
  ① 이 메일이 말하는 것 ② 맥락 — 무엇에 대한 답이고 어떤 경위에서 나왔나
  ③ 나에게 요구되는 것/해야 할 액션(없으면 없다고) ④ 관련해 봐야 할 스레드.
  대상 메일 밖의 사실은 맥락 설명에만 쓰고 반드시 인용을 달라."""


def analyze_mail(store: Store, cfg: Config, mid: int,
                 backend: str | None = None, use_cache: bool = True,
                 progress=None, today: str | None = None,
                 on_event=None, cancel=None) -> dict:
    """메일 1통 분석 — 같은 조사 엔진에 '그 메일 + 소속 스레드'를 심는다.

    인물 브리핑과 달리 범위를 잠그지 않는다(lock_scope=False): 대상 메일이
    가리키는 다른 스레드·발신자·코드명을 라운드 루프가 검색으로 따라간다.
    결과는 ask_cache 에 영구 저장(scope=mail:<id>) — 분석 이력에 나타나고
    이어 묻기·삭제가 그대로 된다."""
    m = store.message(str(int(mid)))
    if not m:
        raise review.AIError(f"메일 #{mid} 을 찾을 수 없습니다")
    # 대상 메일을 맨 앞에 — SEED_MAX(60통) 절단에도 대상은 반드시 남는다.
    seed = [int(mid)] + [r["id"] for r in store.db.execute(
        "SELECT id FROM messages WHERE thread_id=? AND id != ? "
        "ORDER BY sent_on, id", (m["thread_id"], int(mid)))]
    subj = (m["subject"] or "(제목 없음)").strip()[:60]
    q = mail_question(mid, m["subject"] or "")
    # 대상 스레드는 숨김이어도 조사한다(allow_tids) — 사용자가 그 메일의 [분석]을
    # 직접 눌렀다는 것이 곧 명시 의도다. 확장 검색이 잡는 **다른** 숨김 스레드는
    # 여전히 제외된다.
    res = ask(store, cfg, q, backend=backend, use_cache=use_cache,
              progress=progress, today=today, seed_ids=seed,
              scope_key=f"mail:{int(mid)}", guide=_MAIL_GUIDE,
              lock_scope=False, seed_noise=True,
              allow_tids={int(m["thread_id"])},
              on_event=on_event, cancel=cancel)
    res["mail"] = {"mid": int(mid), "thread_id": m["thread_id"],
                   "subject": subj}
    return res


def thread_question(tid: int, subject: str) -> str:
    """쟁점 분석의 자동 질문 — 캐시 키의 재료라 **여기 한 곳**에서만 만든다
    (mail_question 과 같은 이유 — 웹 제출과 엔진이 각자 만들면 캐시가 갈라진다)."""
    subj = (subject or "(제목 없음)").strip()[:60]
    return f"스레드 #{int(tid)} ({subj}) — 쟁점 분석: 쟁점별 입장과 현재 상태"


_THREAD_GUIDE = """- 이 답변은 **스레드 쟁점 분석**이다. 분석의 골격은 answer 가 아니라 **issues** 에 담아라
  — answer 는 검증 후 재작성될 수 있지만 issues 는 그대로 남는다:
  "issues": [{"title": "쟁점명(짧게)", "status": "합의|해소|진행 중|보류|평행선",
              "note": "누가 제기했고 무엇으로 정리됐는지 1~2문장"}]
- 쟁점 등록 기준 — 셋 다 만족할 때만: ① 결론을 요구하며 제기됐다(결정 요청·선택지·
  문제 보고) ② 누군가 다뤘다(입장·반론·확정·진행) ③ "합의됐나/해결됐나/아직인가"를
  물을 수 있다. 이견 없이 확정된 결정도 쟁점이다. 단순 공유·통보·인사·수신 확인·
  다른 쟁점의 진행 보고·스레드의 발단 보고는 쟁점이 아니다(경위·배경으로 보내라).
- status: 의견이 갈렸던 쟁점이면 합의/평행선/보류, 사건·작업이면 해소/진행 중.
  확실치 않으면 빈 문자열로 두라. 쟁점이 하나뿐이면 하나만 — 억지로 나누지 마라.
- 각 claim 에 "issue": 쟁점 번호(1부터)를 달아 근거를 쟁점에 연결하라.
- answer 는 스레드 경위 요약 2~4문장. 이 스레드 밖의 사실은 쓰지 마라."""


def map_thread(store: Store, cfg: Config, tid: int,
               backend: str | None = None, use_cache: bool = True,
               progress=None, today: str | None = None,
               on_event=None, cancel=None) -> dict:
    """스레드 쟁점 분석 — 같은 조사 엔진에 스레드 전체를 심고 범위를 잠근다.

    인물 브리핑처럼 lock_scope=True: 쟁점 분석의 계약은 '이 스레드 안에서 누가
    무엇을 말했나'다. 범위가 열리면 다른 스레드의 문장이 '사람별 입장' 인용으로
    통과해 분석이 오염된다(인용 검증은 정독 본문 대조라 스레드 밖 정독을 막지
    못한다). 결과는 ask_cache 영구 저장(scope=thread:<id>) — 분석 이력에
    나타나고 이어 묻기·삭제가 그대로 된다."""
    tid = int(tid)
    msgs = store.thread_messages(tid)
    if not msgs:
        raise review.AIError(f"스레드 #{tid} 을 찾을 수 없습니다")
    # SEED_MAX(60통) 절단은 앞부분만 남긴다 — 최초 5통(쟁점의 기원·최초 입장)과
    # 최신 나머지(현재 상태)를 남기고 중간을 비운다. 중간은 잠긴 범위 안에서
    # 라운드 루프의 검색이 회수한다.
    ids = [int(m["id"]) for m in msgs]
    thread_ids = list(ids)                 # 잠금 범위 — 절단 전의 스레드 전체
    if len(ids) > SEED_MAX:
        head = ids[:min(5, SEED_MAX)]
        rest = SEED_MAX - len(head)
        ids = head + (ids[len(head):][-rest:] if rest > 0 else [])
    subj = (msgs[0]["subject"] or "(제목 없음)").strip()[:60]
    q = thread_question(tid, msgs[0]["subject"] or "")
    # 대상 스레드는 숨김이어도 조사한다(allow_tids) — 그 스레드의 [쟁점 분석]을
    # 직접 눌렀다는 것이 곧 명시 의도다(analyze_mail 과 같은 판례). 확장이 없는
    # 잠긴 범위라 다른 숨김 스레드는 애초에 들어오지 않는다.
    res = ask(store, cfg, q, backend=backend, use_cache=use_cache,
              progress=progress, today=today, seed_ids=ids,
              scope_key=f"thread:{tid}", guide=_THREAD_GUIDE,
              lock_scope=True, seed_noise=True, allow_tids={tid},
              on_event=on_event, cancel=cancel, scope_ids=thread_ids,
              scope_what=f"스레드 {tid} 의 메일")
    res["thread"] = {"tid": tid, "subject": subj, "n": len(msgs)}
    return res


def history(store: Store, limit: int = 20) -> list[dict]:
    """질문 이력(최신순) — 다시 열어볼 수 있게 id·상태·시각을 함께."""
    out = []
    for row in store.ask_recent(limit):
        try:
            res = json.loads(row["result_json"])
        except (ValueError, TypeError):
            continue
        out.append({
            "id": row["id"], "question": row["question"] or res.get("question", ""),
            "state": res.get("state", ""), "created": row["created"] or "",
            "claims": len(res.get("claims") or []),
            "parent_id": res.get("parent_id"),
        })
    return out


_BASIS_RX = re.compile(r"@(\d+)(?=[~#]|$)")


def basis_of(key: str) -> int | None:
    """캐시 키에서 기준선(그 답이 본 마지막 메일 rowid)을 뽑는다.

    키는 `v2:질문@기준선[~범위][#부모]`인데 **질문과 범위 둘 다 '@'를 품을 수 있다**
    — 인물 브리핑의 범위가 이메일 주소다. 그래서 예전처럼 split('@')[-1] 하면
    'nurisoft.co.kr'을 집어 인물 브리핑의 낡음이 늘 0으로 삼켜졌다.
    기준선만이 '@숫자' 뒤에 ~ 나 # 나 끝이 오므로 그 패턴의 마지막 매치를 쓴다."""
    hits = _BASIS_RX.findall(key or "")
    return int(hits[-1]) if hits else None


def _stale_of(store: Store, key: str) -> int:
    """그 답 이후 들어온 메일 수 — 낡았는지 사용자가 판단할 재료. 못 읽으면 0.

    **세어야 한다. 빼면 안 된다**(2026-08-11). 종전에는 두 rowid 의 차를 그대로
    개수로 썼는데, 번호가 날짜 기반이 되면서 하루만 넘어가도 차이가 100,000 이
    된다(모의 검증에서 3 이어야 할 값이 1,200,000 이었다). id 는 신원이지
    카운터가 아니다.
    """
    basis = basis_of(key)
    return store.count_after(basis) if basis is not None else 0


def _load_all(store: Store, limit: int = 500) -> dict:
    """{id: 문답 dict} — parent_id 로 대화를 잇기 위한 원자료.

    key 도 함께 실어 둔다 — 목록이 대화별 낡음을 계산할 때 행마다 다시 조회하지
    않기 위해서다(대화 40개면 40번의 ask_by_id 가 된다)."""
    by_id: dict[int, dict] = {}
    for row in store.ask_all(limit):
        try:
            res = json.loads(row["result_json"])
        except (ValueError, TypeError):
            continue
        res["id"] = row["id"]
        res["created"] = row["created"] or ""
        res["key"] = (row["key"] if "key" in row.keys() else "") or ""
        by_id[row["id"]] = res
    return by_id


def _root_of(by_id: dict, i: int) -> int:
    """이 문답이 속한 대화의 뿌리(첫 질문) id — parent 체인을 거슬러 오른다."""
    seen = set()
    while i not in seen:
        seen.add(i)
        p = by_id.get(i, {}).get("parent_id")
        if not p or p not in by_id:
            break
        i = p
    return i


def conversations(store: Store, limit: int = 40) -> list[dict]:
    """대화 목록(최근 활동순) — 하나가 '질문→추가질문' 한 덩어리.

    ChatGPT/Claude 의 왼쪽 대화 목록에 대응. 뿌리 질문을 제목으로, 마지막
    답변 상태·주고받은 횟수·마지막 시각을 함께 준다.

    stale = 마지막 답 이후 들어온 메일 수. 목록에서 석 달 전 '확인됨'과 오늘
    '확인됨'이 똑같아 보이면 낡은 결론을 그대로 믿게 된다 — 이 도구가 막으려는
    바로 그 일이다. ask_basis() 는 한 번만 부르고 대화마다 뺄셈만 한다."""
    by_id = _load_all(store)
    groups: dict[int, list[dict]] = {}
    for i in by_id:
        groups.setdefault(_root_of(by_id, i), []).append(by_id[i])
    convs = []
    for rid, members in groups.items():
        members.sort(key=lambda m: (m["created"], m["id"]))
        last = members[-1]
        seen = basis_of(last.get("key", ""))
        convs.append({
            "id": rid, "title": by_id[rid].get("question", ""),
            # 빼지 않고 센다 — _stale_of 의 주석 참고
            "stale": store.count_after(seen) if seen is not None else 0,
            "turns": len(members), "last": last["created"],
            "state": last.get("state", ""),
        })
    convs.sort(key=lambda c: (c["last"], c["id"]), reverse=True)
    return convs[:limit]


def transcript(store: Store, member_id: int) -> dict | None:
    """한 대화의 전체 문답 — 뿌리부터 시간순. member_id 는 대화 내 아무 id.

    반환 {root, title, turns: [문답 dict…], latest_id, stale}. 각 문답은 load()
    와 같은 형태(그때의 답 보존)이고, 이어 묻기는 latest_id 를 parent 로 쓴다."""
    by_id = _load_all(store)
    if member_id not in by_id:
        return None
    root = _root_of(by_id, member_id)
    turns = sorted((m for i, m in by_id.items() if _root_of(by_id, i) == root),
                   key=lambda m: (m["created"], m["id"]))
    for m in turns:                          # 각 답의 낡음 정도(그 뒤 새 메일 수)
        m["stale"] = _stale_of(store, m.get("key", ""))
        m["cached"] = True
    return {"root": root, "title": by_id[root].get("question", ""),
            "turns": turns, "latest_id": turns[-1]["id"],
            "stale": turns[-1].get("stale", 0)}


def conversation_ids(store: Store, member_id: int) -> list[int]:
    """이 문답이 속한 대화의 전체 rowid — 삭제(정리)용. member_id 는 아무 턴."""
    by_id = _load_all(store)
    if member_id not in by_id:                   # 500행 한도 밖·깨진 행 — 단건이라도
        return [int(member_id)] if store.ask_by_id(member_id) else []
    root = _root_of(by_id, member_id)
    return [i for i in by_id if _root_of(by_id, i) == root]


def load(store: Store, rid: int) -> dict | None:
    """저장된 답변 그대로 열기 — 새 메일이 와도 그때의 답을 보존한다."""
    row = store.ask_by_id(rid)
    if not row:
        return None
    try:
        res = json.loads(row["result_json"])
    except (ValueError, TypeError):
        return None
    res["id"] = row["id"]
    res["cached"] = True
    res["created"] = row["created"] or ""
    res["stale"] = _stale_of(store, row["key"] or "")
    return res


# ───────────────────────────────────────────────── 렌더(CLI)

_MARK = {"확인됨": "✔", "상충함": "⚠", "근거 부족": "·"}


_ROLE_ORDER = {"결론": 0, "근거": 1, "배경": 2}


def _by_role(claims: list[dict]) -> list[dict]:
    """결론 → 근거 → 배경 순. role 이 없는 옛 답은 순서가 그대로 유지된다."""
    return sorted(claims, key=lambda c: _ROLE_ORDER.get(c.get("role"), 2))


def _quote_line(c: dict) -> str:
    """인용 + 원문 앞뒤 문맥(있으면). 문맥은 「」 밖에 둬 근거와 구분된다."""
    ctx = c.get("context") or {}
    pre, post = ctx.get("pre", ""), ctx.get("post", "")
    body = f"「{c['quote']}」"
    if pre:
        body = f"…{pre} " + body
    if post:
        # 쉼표·마침표로 이어지면 앞 공백을 넣지 않는다 (「…」 , 처럼 뜨는 것 방지)
        body += ("" if post[0] in ",.;:)]}" else " ") + f"{post}…"
    return body


def render_text(res: dict) -> str:
    """CLI 출력 — 상태·답변·근거·조사 범위."""
    s = res["scope"]
    head = f"{_MARK.get(res['state'], '')} {res['state']}"
    if res.get("cached"):
        head += "  (저장된 답변"
        head += f" · 이후 새 메일 {res['stale']}통)" if res.get("stale") else ")"
    out = [head, ""]
    if res.get("parent_question"):
        out += [f"↳ 추가 질문 · 원 질문: {res['parent_question']}", ""]
    if res.get("headline"):
        out += [res["headline"], ""]
    if res["answer"]:
        out += [res["answer"], ""]

    if res.get("issues"):
        out.append("쟁점")
        for it in res["issues"]:
            line = f"  · {it['title']}"
            if it.get("status"):
                line += f" [{it['status']}]"
            out.append(line)
            if it.get("note"):
                out.append(f"      {it['note']}")
        out.append("")

    if res["conflicts"]:
        out.append("부딪히는 근거")
        for c in res["conflicts"]:
            out.append(f"  [{c['label']}] {c['value']} · {c['sent_on'][:10]} "
                       f"{c['sender']} #{c['mid']}")
            out.append(f"      「{c['quote']}」")
        out.append("")
    if res["claims"]:
        out.append("근거")
        for c in _by_role(res["claims"]):
            out.append(f"  · {c['text']}")
            out.append("      " + _quote_line(c))
            out.append(f"      — {c['sender']} {c['sent_on'][:16]} #{c['mid']} "
                       f"(스레드 {c['thread_id']})")
        out.append("")
    if res.get("open"):
        out.append("열린 것")
        for o in res["open"]:
            out.append(f"  · {o['text']}")
            out.append("      " + _quote_line(o) + f" — #{o['mid']}")
        out.append("")
    if res["leads"]:
        out.append("여기부터 보면 됩니다")
        for ld in res["leads"]:
            out.append(f"  · {ld['subject']} — {ld['why']} (스레드 {ld['thread_id']})")
        out.append("")

    out.append("조사 범위")
    for query in s["queries"]:
        out.append(f"  검색: {query}")
    if s.get("span"):
        out.append(f"  근거 {s['span']}")
    for part in (s.get("partial") or [])[:3]:
        out.append(f"  일부만 본 스레드 {part}")
    line = (f"  훑음 {s['hits']}건 · 정독 {s['read']}통 · AI {s['calls']}콜"
            f" · {s['backend']}")
    if s["dropped"]:
        line += f" · 인용 검증 탈락 {s['dropped']}"
    if s.get("trimmed"):
        line += f" · 근거 밖 문장 {s['trimmed']}개 제외"
    out.append(line)
    if res.get("id"):
        out += ["", f"이어서 묻기:  mailkb ask \"추가 질문\" --follow {res['id']}"]
    return "\n".join(out)
