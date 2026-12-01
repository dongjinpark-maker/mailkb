# Minerva CLI Reference

조사 에이전트가 Minerva의 현재 명령을 정확히 선택하도록 하기 위한 **명령 참조**다.
어떤 도구를 언제 쓰는지·조사 절차·답변 규율은
[minerva-researcher.md](minerva-researcher.md)에 있다.
예시는 모두 가상 값이며 실제 메일, 이름, 주소, 사내 경로를 포함하지 않는다.

## 실행 규칙

저장소 루트에서 실행한다.

```bash
<PYTHON> -m mailkb [--home <HOME>] <COMMAND> [OPTIONS]
```

- `<PYTHON>`: Windows는 보통 `python`, Linux/WSL은 보통 `python3`
- `--home`은 하위 명령보다 앞에 둔다.
- 데이터 홈 우선순위: `--home` > `MAILKB_HOME` > 저장소의 `data/`
- 옵션이 불확실하면 `<PYTHON> -m mailkb <COMMAND> --help`로 확인한다.
- 실제 운영 홈 경로를 답변이나 저장소 문서에 기록하지 않는다.

## 조회 명령 (AI 호출 0)

### `ls`: 최근 메일 목록

```bash
<PYTHON> -m mailkb ls --limit 30
<PYTHON> -m mailkb ls --today --limit 50
<PYTHON> -m mailkb ls --unanswered
```

`--today`는 오늘 메일, `--unanswered`는 미답변 스레드를 표시한다. 구조화 출력은
지원하지 않으므로 대량 조사보다 최근 상태 확인에 사용한다.

### `search`: 메일 검색

```bash
<PYTHON> -m mailkb search '프로젝트 알파 일정' --limit 20 --json
<PYTHON> -m mailkb search 'from:sender@example.invalid after:2026-01 "최종 일정"' --json
<PYTHON> -m mailkb search 'thread:42 변경' --json
```

기본 검색은 로컬 FTS/필터만 사용한다. 에이전트 조사는 출력이 안정적인 `--json`을
우선한다(`--ai` 는 AI 검색 — 조회가 아니다).

`--json` 결과의 주요 필드:

| 필드 | 의미 |
|---|---|
| `id` | `show`에 사용할 메일 ID |
| `thread_id` | `thread`에 사용할 스레드 ID |
| `subject` | 제목 |
| `sender`, `sender_addr` | 발신자 표시명과 주소 |
| `date` | 발신 시각(분 단위 표시) |
| `is_sent` | 내가 보낸 메일 여부 |
| `has_attach` | 첨부 존재 여부 |
| `tier` | 검색 완화 단계. 낮을수록 직접적인 일치. 1 연속구 · 2 단어 AND · 3 부분일치 AND · 4 단어 OR(관련 낮음). 본문 검색어 없이 필터만 쓴 질의는 0 |
| `snippet` | 후보 확인용 발췌. `⟪...⟫`는 일치 강조 |

### 검색 DSL

| 표현 | 의미 | 예시 |
|---|---|---|
| 일반 단어 | 제목·본문 검색 | `납기 검토` |
| `"정확한 구"` | 연속 구 검색 | `"최종 승인"` |
| `from:` | 발신자 이름·주소 | `from:sender@example.invalid` |
| `to:` / `cc:` | 수신·참조 대상 | `to:"프로젝트 팀"` |
| `after:` | 날짜 이상, 포함 | `after:2026-01-01` |
| `before:` | 날짜 미만, 제외 | `before:2026-07-01` |
| `after:` / `before:` 상대값 | 오늘 기준 `Nd`·`Nw`·`Nm`·`Ny` | `after:2w` (최근 2주) |
| `-낱말` / `-"구"` | 빼기 — 제목·본문에 그것이 든 메일 제외 | `양자화 -회식` |
| `on:` | 해당 일·월·연도 | `on:2026-06` |
| `is:` | 상태·방향 | `is:unread`, `is:sent`, `is:flagged` |
| `has:attachment` | 첨부가 있는 메일 | `has:attachment` |
| `file:` | 첨부 파일명 | `file:schedule.xlsx` |
| `thread:` | 특정 스레드 | `thread:42` |
| `#번호` | 메일 한 건(그 번호의 메일) | `#26090736001` |

`#번호`는 **메일** 한 건이다 — 스레드는 `thread:`다. 두 번호는 같은 번호
공간에서 따로 발급되므로 한 수가 양쪽에 다 있을 수 있다(겹쳐도 `#N`은
메일로만 해석한다).

메모 번호(`#26111099001` — 날짜 뒤가 `99`)는 메일 번호가 아니다. `search` 는 메일만
찾으므로 메모 번호를 주면 0건이다 — 메모는 `ask --context` 가 관련분을 보여 준다.

`is:`는 `unread`, `read`, `sent`, `received`, `flagged`를 지원한다. 날짜는
`YYYY`, `YYYY-MM`, `YYYY-MM-DD`를 사용할 수 있고, `after:`·`before:`는 오늘 기준
상대값(`7d`, `2w`, `3m`, `1y`)도 받는다. OR 문법은 없으므로 변경 신호는
필요하면 여러 번 검색한다. 빼기(`-낱말`)는 연산자에는 쓸 수 없다(`-from:` 없음).

현재 상태를 묻는 질문의 권장 검색 순서:

```bash
<PYTHON> -m mailkb search '프로젝트 알파 "최종 일정" after:2026-01' --json
<PYTHON> -m mailkb search '프로젝트 알파 변경 after:2026-01' --json
<PYTHON> -m mailkb search '프로젝트 알파 취소 after:2026-01' --json
<PYTHON> -m mailkb search '프로젝트 알파 보류 after:2026-01' --json
```

### `show`: 한 메일의 인용 제거 본문

```bash
<PYTHON> -m mailkb show 481
<PYTHON> -m mailkb show '<MESSAGE-ID>'
```

메일 ID 또는 Message-ID를 받는다. 제목, 발신자, 수신자, 시각, 스레드 ID,
첨부 파일명, **Message-ID**, 인용 제거 본문을 평문으로 출력한다. 수신자와 참조는
있으면 **이메일 주소 그대로** 나온다 — 질문에 필요 없는 식별자는 답변이나 로그에
옮기지 않는다(개인정보 최소화). 최종 답변의 짧은 원문 인용은 이 출력에서 확인한다.

### `thread`: 스레드 전체 시간선

```bash
<PYTHON> -m mailkb thread 42
```

스레드의 현안 브리핑(있으면)과 메시지를 시간순 평문으로 출력한다. 변경 전후,
회신 여부, 최신 발언을 확인할 때 사용한다. 긴 스레드는 출력이 커질 수 있고
JSON·메시지 수 제한 옵션은 아직 없다.

### `ask --history` / `ask --show`: 저장된 분석 열람

```bash
<PYTHON> -m mailkb ask --history
<PYTHON> -m mailkb ask --show 42
```

이 두 형태는 **AI를 호출하지 않고** 이미 저장된 분석만 읽는다. `--history`는
번호·시각·상태·근거 수·질문을 나열하고, `--show`는 그 답을 근거와 인용까지 그대로
출력한다. 조사를 시작하기 전에 같은 질문이 이미 처리됐는지 확인하면 중복 조사를
피할 수 있다.

`--show` 출력은 이 순서다 — **상태 · 한 줄 결론 · 경위 · (쟁점) · (부딪히는 근거) ·
근거 · 열린 것 · 여기부터 보면 됩니다 · 조사 범위**. 근거는 **결론 → 이유 → 배경**
순으로 묶여 있고 각 인용에 원문 앞뒤 문맥이 붙는다. '쟁점' 절은 웹의 스레드 쟁점
분석 결과에만 있다 — `제목 [상태]` 형식이고 상태는 합의·해소·진행 중·보류·평행선
다섯 어휘뿐이다(상태가 비어 있으면 엔진이 판정을 유보한 것이니 그대로 옮긴다).

출력 머리의 `(저장된 답변 · 이후 새 메일 N통)`은 그 답이 만들어진 뒤 들어온 메일
수다. N이 크면 낡았을 수 있으므로 결론을 그대로 옮기지 말고 최신 근거를 다시
확인한다. 저장된 답은 그때의 판정이다 — 오래된 기록일수록 인용을 `show`로 직접
대조한 뒤 인용한다.

### `ask --context`: 엔진이 실을 지침·노트·지식·메모 보기

```bash
<PYTHON> -m mailkb ask --context '프로젝트 알파 최종 일정 뭐였지?'
```

**AI 를 호출하지 않고** 엔진이 그 질문의 프롬프트에 실을 결정론 문맥을 같은
함수로 보여 준다 — `[사용자 지침]`(`<HOME>/ai-rules.md`, 주석 제거) ·
`[내 노트 — 관련]` · `[지식 — 관련]` · `[내 메모 — 관련]`. 숨긴 스레드는 엔진과
같이 빠진다. 비어 있으면 왜 비었는지(지침 파일 경로·색인 건수)를 말한다.
노트·지식·메모 색인을 파일에 맞추는 재색인이 먼저 돈다(색인은 파일의 미러 —
되돌릴 것이 없다). 질문 없이 `--context` 만 주면 지침과 색인 건수만 낸다.

**메모**는 사용자가 메일과 무관하게 직접 적은 기록·할 일이다(`<HOME>/vault/memo/`,
한 건에 파일 하나). 메일에 없는 사정(구두 결정, 누가 한 말)이 들어 있을 수 있고
**낡았을 수도 있다** — 머리 줄의 종류·기한·고친 날을 본다
(`- [#26111099001] 제목 (할 일 · 기한 2026-11-20 · 고침 2026-11-18)`).
노트·지식과 같이 **출발점이지 근거가 아니다** — 인용은 정독 본문에서만 한다.

### `waiting`: 내 답을 기다리는 스레드 (읽는 형태)

"내가 답해야 할 게 뭐가 남았지"에 답하는 목록이다. 아래 세 형태는 **아무것도 바꾸지 않는다.**

```bash
<PYTHON> -m mailkb waiting                    # 목록
<PYTHON> -m mailkb waiting --dismissed        # '처리함'으로 내린 목록
<PYTHON> -m mailkb waiting --done-older 21    # 21일 넘게 묵은 것만 — --yes 가 없으면 목록만
```

출력(가상 값):

```
내 답을 기다리는 스레드 3개 · 21일 넘게 묵은 것 1개
  #128       0일째  김민수 팀장      RE: INT8 양자화 정확도 회귀 — 방식 결정 필요
  #138       2일째  박지현 책임      MPW 셔틀 탑승 승인 요청
  #56       13일째  정우진 수석      RE: PDK 2.1 마이그레이션 일정 공유

── 21일 넘게 묵은 것 (메일 은하에는 그리지 않습니다) ──
  #38       34일째  한예린 주임      실험 추적 대시보드 개편 안내
```

- `#번호` 는 **스레드 ID** — `thread <번호>` 로 그대로 읽는다.
- `N일째` 는 그 요청 메일을 받은 날부터 오늘까지의 달력 날수다.
- 묵은 것의 기준은 설정 `review.queue_max_days`(기본 21일, 0 이면 구분 없음)다.
- **이 판정은 거칠다.** 정규식으로 "요청으로 보이는 메일 + 내가 아직 답하지 않음"을 잡고,
  놓치지 않는 쪽으로 넉넉히 잡는다(주간 보고의 '내 차례'와 같은 판정기). 목록에 있다고
  "사용자가 답해야 한다"고 단정하지 않는다 — 판단이 필요하면 `thread <번호>` 로 본문을 읽는다.
- 닫히는 조건은 **사용자의 실질 답장**(또는 상대의 철회)뿐이다. 회의·구두로 끝낸 것은 계속
  남는다 — 그것을 내리는 길이 아래 '처리함'이다.

### 그 밖의 조회

- `audit [--sample --report]`: 분류 판정과 근거 확인 (`--label` 은 대화형 쓰기 — 제외)
- `noise [--limit]`: 발신자별 수신량·차단 후보 — 이 명령 자체는 아무것도 안 바꾼다
- `stats`: 메시지·스레드·인물 수, DB 크기, FTS 상태

### `wiki`: 주제 위키의 찾기·대조 (AI 호출 0)

`/mail-wiki` 가 쓰는 명령이다. 절차와 페이지 규약은 [minerva-wiki.md](minerva-wiki.md)에
있고, 여기는 명령 형태만 적는다. `<주제>` 는 주제 이름·파일 이름·파일 경로 어느 것이든 된다.

```bash
<PYTHON> -m mailkb wiki status [--json]
<PYTHON> -m mailkb wiki scan --topic '프로젝트 알파' --alias '알파,ALPHA-1'
<PYTHON> -m mailkb wiki scan --page '프로젝트 알파' [--limit 40]
<PYTHON> -m mailkb wiki scan --page '프로젝트 알파' --thread 42
<PYTHON> -m mailkb wiki check '프로젝트 알파'
<PYTHON> -m mailkb wiki report
<PYTHON> -m mailkb wiki leak <글 파일>
<PYTHON> -m mailkb wiki freeze '프로젝트 알파'
<PYTHON> -m mailkb wiki unfreeze '프로젝트 알파'
```

| 명령 | 출력 | 종료 코드 |
|---|---|---|
| `wiki status` | 주제마다 새 메일·새 확정 스레드·새 후보·판정 대기 후보·표시 안 된 지난 기한. 동결된 주제는 `[동결 <날짜>]` 와 기준 뒤에 온 관련 메일 수 하나만 | 0 |
| `wiki scan --topic` | JSON — `confirmed_threads[].messages_all`(메일 본문), `candidates`, `alias_variants_found`, `noise_excluded`, `format`, `code`, `through`, `seq`, `batch`. 메일마다 `day`(경위 줄 머리에 쓸 날짜) | 이미 있는 주제면 2 |
| `wiki scan --page` | JSON — `nothing_new`, `new_messages`, `new_confirmed_threads`, `candidates`, `deadlines_passed_unmarked`, `terms_hits_outside`, `threads_table`, `through_after_update`, `seq_after_update`, `batch` | 동결됐거나 읽을 수 없는 형식이면 2 |
| `wiki scan --page --thread` | JSON — 그 스레드의 `messages`(`seq` 까지 도착한 것만), `message_ids`, `held_for_update`, `now_in_page`, `threads_table_if_added` | 동결됐거나 읽을 수 없는 형식이면 2 |
| `wiki check` | JSON — `ok`, `errors`, `warnings`, `marks`, `previous_lines_kept` | 실패면 1 |
| `wiki report` | 평문 — 주제는 고정 코드(`T-k3f9` 꼴)로만 나오는 수치 + 작업 메모 원문 | 0 |
| `wiki leak` | JSON — `ok`, `found[].kind`/`what` | 걸리면 1 |
| `wiki freeze` · `wiki unfreeze` | JSON — `ok`, `changed`, `frozen`, `related_since`, `note`. 페이지의 동결 표시(머리말 `frozen:`·머리 줄)와 `index.md`·`log.md` 를 고친다 | 읽을 수 없는 형식이면 2 |

- 메일 한 통은 `id`·`date`·`sender`·`body`(보존 인용을 뗀 신규 작성분) 이고, 있으면
  `attachments_unread`(읽지 못한 첨부 이름)·`earlier_context_not_citable`(보존된 이전
  대화 — 이해용, 인용 금지)·`body_truncated`·`arrived_late`(발신은 기준 시각보다 앞인데
  뒤늦게 들어온 메일) 가 붙는다.
- '새 메일'은 발신 시각이 아니라 **도착 순서**로 가른다 — 페이지 머리말의 `seq` 뒤에
  도착한 메일이 새 메일이다. 수집 범위를 넓혀 들어온 옛 메일도 빠지지 않는다.
- 자동 알림 발신자·숨긴 스레드·Outlook 에서 사라진 메일은 재료에 실리지 않는다.
- `scan`·`check` 는 `<HOME>/vault/wiki/.history/` 에 실행 기록 한 줄(시각·명령·건수)을
  남기고, `check` 는 통과한 판의 사본을 거기 둔다. DB 에는 쓰지 않는다. 페이지 파일을
  고치는 명령은 `freeze`·`unfreeze` 뿐이고, 그것도 동결 표시만 고친다.
- `scan`·`check`·`status`·`report`·`freeze`·`unfreeze` 는 `--today YYYY-MM-DD` 로 기준일을 바꿀 수 있다(시험용).

## AI 를 부르는 명령 — 플래그가 없어도 부른다

**다섯이다**: `ask <질문>` · `ask --person` (각 최대 12콜) · `thread-diag` ·
`person-diag` (각 1콜/건) · `diagnose` (백엔드마다 시험 호출 1회). 그 밖에
`--ai` 옵션(`search --ai` · `review --ai` · `weekly --ai`)이 있다. 플래그 유무로
판단하지 말고 이 목록을 기준으로 삼는다. **사용자가 명시적으로 요청할 때만
실행한다**(researcher 규칙 — 조사의 기본 경로는 조회 확보 + 세션 직접 분석이고,
엔진의 기존 산출·재료를 읽는 `--history`/`--show`/`--context` 는 조회다).

### `ask`: 근거 달린 답 (최대 12콜)

```bash
<PYTHON> -m mailkb ask '프로젝트 알파 최종 일정 뭐였지?'
<PYTHON> -m mailkb ask '그럼 누가 승인했지?' --follow 42
<PYTHON> -m mailkb ask --person sender@example.invalid
<PYTHON> -m mailkb ask '프로젝트 알파 최종 일정?' --fresh --backend sonnet
```

조사 라운드 루프(조사 최대 6 → 답변 → 의미 검증 → 조건부 재작성)를 돌려 근거가 달린
답을 만들고 결과를 분석 이력에 저장한다. 인용 대조와 반전 검색(변경·취소·최종)을
프롬프트 지시가 아니라 **코드로** 강제하고, 상태는 강등만 한다(승격 없음).
재작성본의 마지막 관문도 AI 가 아니라 코드다 — 검증을 통과한 근거 밖의 수량·날짜가
문장에 나타나면 그 문장을 버리고, 버린 수를 조사 범위 줄에 `근거 밖 문장 N개 제외`
로 밝힌다(2026-08-25).

- `--follow <번호>`: 그 답에 이어 묻는다. 이전 조사의 정독 목록과 질의를 승계한다.
- `--person <주소>`: 그 사람과의 최근 교신으로 범위를 고정한 브리핑.
- `--fresh`: 캐시를 무시하고 다시 조사한다.

### `thread-diag` / `person-diag`: 현안 브리핑 (1콜/건)

```bash
<PYTHON> -m mailkb thread-diag 42          # 또는 --pick 8 (최근 활동 우선 자동 선정)
<PYTHON> -m mailkb person-diag sender@example.invalid
```

웹 [현안 브리핑] 버튼과 같은 산출을 터미널로. 슬롯은 정리·문제·원인·방향·먼저 할
일·배경·모르는 것이고, 문제·배경의 근거만 원문과 대조해 통과한 것이 남는다.
`person-diag` 는 그 사람과 주고받은 최근 스레드 원문을 재료로 쓴다(프로필 등
AI 산출은 넣지 않는다). 두 명령 모두 그 스레드의 내 노트·그 스레드에서 나온
승인 지식·사용자 지침을 문맥 블록으로 함께 싣는다 — 근거는 여전히 메일 본문에서만.
환경 점검용 `diagnose` 와 다른 명령이다.

`thread-diag` 는 **내가 받기 전에 오간 발언**(중간에 참조로 들어온 스레드의 첫
메일에 인용으로 실려 온 것)도 **받은 메일과 똑같이** 재료로 읽고 근거로 받는다 —
발언 하나가 메일 한 통이다. 그런 근거에는 출처가 붙는다 —
`근거: "…"  ← 앞선 대화 · 07-21 오태양 책임`. **이 문장은 받은 메일의 본문이
아니다**: `show`·`search` 로 찾으면 발신자가 인용을 실어 온 사람으로 나오므로,
누가 한 말인지는 이 표기를 따른다. 이름 없이 `← 앞선 대화` 만 붙었으면 코드가
그 발언의 주인을 읽지 못한 것이다 — 사람을 지목하지 않는다. `person-diag` 는 그
발언을 재료로도 근거로도 쓰지 않는다.

### `diagnose`: 환경 진단 (백엔드마다 시험 호출 1회)

역할이 쓰는 백엔드마다 짧은 시험 호출을 보낸다 — 기본 설정이면 sonnet·opus 2콜.
`--backend <이름>` 을 주면 그것 하나만. **`doctor` 와 헷갈리지 않는다: `diagnose`
는 AI 를 부르고 `doctor` 는 부르지 않는다.**

## 부작용 명령 — 사용자가 요청할 때만

| 명령 | 부작용 |
|---|---|
| `init` | 데이터 홈·설정 파일 생성 |
| `sync [--source --since --full]` | 사서함을 읽어 DB·파생 상태 갱신 — Windows Outlook COM, 수 분 걸릴 수 있다 |
| `note <스레드ID>` | vault 에 지식 노트 템플릿 생성 — **쌓기만 하는** 작업이라 자율 실행 예외 |
| `review [--date --ai]` | 일간 회고 — vault 에 파일을 쓴다. `--ai` 는 3콜 고정(보통 1~4분 · 바쁜 날 최대 10분) |
| `weekly [--weeks --ai]` | 주간 보고 — **`--ai` 없이도** vault 에 파일을 쓴다 |
| `hide <스레드ID> [--undo]` | 표시·추적 판정이 바뀌고 **AI 재료에서도 빠진다**(아래) |
| `waiting --done <번호…>` · `--undo <번호…\|all>` · `--done-older [일] --yes` | 그 스레드의 열린 요청을 '처리함'으로 내린다(메일은 그대로, 새 요청이 오면 다시 열림) — 주간 보고의 '내 차례'·메일 은하의 혜성에서 빠진다. **인자 없는 `waiting` 과 `--dismissed`, `--yes` 없는 `--done-older` 는 읽기만 한다.** 절차는 아래 '처리함' 절 |
| `block` / `unblock <주소>` | 로컬 차단 목록 변경 (Outlook 수신 규칙은 안 만든다) |
| `open <번호>` / `attach <스레드ID>` | Windows Outlook 을 연다 / 첨부를 vault 에 저장 |
| `serve [--port --open --app]` | 장기 실행 로컬 웹 서버 |
| `audit --label` | 대화형으로 `<HOME>/labels.jsonl` 수정 |
| `doctor` | AI 호출 0 이지만 Windows 에서 Outlook 을 열어 보안 경고가 뜰 수 있다 |

**숨긴 스레드는 AI 재료에서도 빠진다** — 회고·수확·분석·AI 검색·인물 요약 전부.
그래서 `ask` 가 "근거 부족"이라 해도 **메일에 없다는 뜻이 아니다**. CLI
`search`/`show` 는 숨김을 보므로 어긋나면 그쪽으로 교차 확인한다. 예외는
사용자가 그 메일에서 [분석]을 직접 누른 경우뿐이다.

### 처리함 — `waiting --done` · `--undo` · `--done-older --yes`

'처리함'은 그 스레드의 **지금 열린 요청 메일 한 통**에 "더 답할 필요 없음"을 남긴다.

| 바뀌는 것 | 안 바뀌는 것 |
|---|---|
| `waiting` 목록 · 주간 보고의 '내 차례' · 메일 은하의 혜성에서 빠진다 | 메일·스레드는 그대로 — 목록·검색·`show`·`thread`·AI 재료에 남는다(`hide` 와 다르다). Outlook 도 건드리지 않는다 |

같은 스레드에 **새 요청이 오면 자동으로 다시 열린다.** 되돌릴 수 있다.

**사용자가 요청할 때만 실행한다.** 에이전트가 "답할 필요 없어 보인다"고 스스로 판단해 내리지
않는다 — 무엇을 내릴지는 사용자가 정한다. 사용자가 제목이나 사람으로 가리키면, 먼저 `waiting`
목록에서 번호를 찾아 **어느 것인지 확인받고** 내린다.

```bash
<PYTHON> -m mailkb waiting --done 128 151        # 골라서 내린다 (# 을 붙여도 된다: --done '#128')
<PYTHON> -m mailkb waiting --undo 128            # 되돌린다
<PYTHON> -m mailkb waiting --undo all            # 내린 것 전부 되돌린다
<PYTHON> -m mailkb waiting --done-older 21 --yes # 21일 넘게 묵은 것 전부 내린다
```

**한꺼번에 내릴 때는 두 번에 나눠 실행한다.**

1. `waiting --done-older <일>` — `--yes` 없이. 대상 목록과 개수가 나온다.
2. 그 개수와 목록을 **사용자에게 보여 주고 확인받는다.**
3. 같은 명령에 `--yes` 를 붙여 실행한다. `처리함 N개` 를 사용자에게 전한다.

처음부터 `--yes` 를 붙이지 않는다. 날수는 1 이상의 숫자로 직접 쓴다(0·음수·빈 값은 거절된다).
날수를 생략하면 `review.queue_max_days` 를 쓴다.

출력과 종료 코드:

- 내린 줄: `처리함 #128 <제목> · <보낸 사람> · <날짜> — 새 요청이 오면 다시 열립니다`.
  **이 줄을 사용자에게 그대로 전한다** — 번호를 잘못 쳤다면 여기서 드러난다.
- `#<번호> 내 답을 기다리는 요청이 아닙니다 — 바꾸지 않았습니다`: 번호가 틀렸거나, 이미
  답장으로 닫혔거나, 숨긴 스레드다. 아무것도 바뀌지 않았다.
- 종료 코드 `0` = 요청한 것을 모두 했다 · `1` = 하나라도 못 했다(메시지를 읽는다) ·
  `2` = 인자가 틀렸다. `--done`·`--undo`·`--done-older`·`--dismissed` 는 **한 번에 하나만** 받는다.
- `내리지 않은 것 N개 — 그 사이 상태가 바뀌었습니다`: 목록을 만든 뒤 답장을 보냈거나 새 요청이
  왔다. `waiting` 으로 다시 본다.
- `…DB 를 쓰는 중입니다`: 동기화가 도는 중이다. 위에 찍힌 것까지만 반영됐다 — 잠시 뒤 다시
  실행한다.

되돌리기에서 알아 둘 것:

- `--undo all` 은 **되돌린 뒤 다시 내릴 수 있는 것만** 되돌리고, 나머지는 `건너뜀 N개` 로 알린다
  (예전 화면에서 내린 '확인 후보'·숨긴 스레드의 기록 — 번호를 직접 주면 되돌린다).
- 내린 것이 무엇인지는 `waiting --dismissed` 로 본다.

하지 않는 것:

- **`hide` 로 대신하지 않는다.** `hide` 는 스레드를 목록·추적·AI 재료에서 통째로 뺀다 —
  "답할 필요 없음"과 뜻이 다르다.
- 목록에 없는 번호를 짐작으로 넣지 않는다. 번호는 방금 본 `waiting` 출력에서만 가져온다.
- 목록을 본 뒤 시간이 지났으면 다시 `waiting` 을 보고 내린다 — 그 사이 같은 스레드에 새 요청이
  왔을 수 있다(내린 줄의 제목·날짜로 확인한다).

## 현재 한계

- 구조화 출력(JSON)은 `search --json` 과 `wiki scan`·`check`·`leak`·`status --json` 뿐이다.
  `show`, `thread` 등은 평문이다.
- CLI 조회 명령도 현재 DB 연결 자체는 엄격한 SQLite read-only 모드가 아니다 —
  위 분류를 권한 보장이 아닌 에이전트 행동 제한으로 취급한다.
- 결정 기록과 인물 dossier를 전용 JSON으로 조회하는 명령은 아직 없다.
- 첨부 본문, Jira, Confluence 자료를 읽는 명령은 아직 없다.
- 긴 본문·스레드의 출력 크기 제한이 없으므로 후보를 먼저 좁혀야 한다.

이 한계를 넘는 정보가 필요하면 추측하지 말고 어떤 조회 기능이 부족한지 답변에
명시한다.
