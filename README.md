# 2중 확인 시스템 (교차검증)

Claude가 만든 결과물(문서, 엑셀·재무모델, 프레젠테이션, 코드)을 독립 검토자가 다시 검토하는 시스템입니다.

검토자는 순서대로 시도하며, 처음 성공한 검토자의 결과를 씁니다.
1. **Gemini** (Google, 무료 등급): 다른 회사 모델이라 교차검증 효과가 가장 큽니다.
2. **Claude** (별도 인스턴스): 작업 맥락과 사용자 설정을 모르는 새 Claude가 검토합니다. 추가 비용 없음.
3. (선택) **OpenAI**: API 크레딧이 있으면 `REVIEW_PROVIDERS=openai,gemini,claude`로 켭니다.
검토를 거치지 않은 결과물은 사용자에게 전달되지 않도록 Claude Code 훅으로 강제합니다.

## 설치

```bash
bash install.sh
```

설치하면 다음이 등록됩니다.
- `~/.claude/CLAUDE.md`: 검토 절차 규칙 (`RULES.md` 내용)
- `~/.claude/settings.json`: 두 가지 훅
  - SessionStart: 세션 시작 시점의 파일을 기준선으로 기록 (원래 있던 파일은 검토 대상에서 제외)
  - Stop: 새로 만들었거나 바뀐 결과물 중 검토받지 않은 것이 있으면 응답 종료를 막음

여러 번 실행해도 설정이 중복되지 않습니다. Claude Code 클라우드 세션은 매번 새 컨테이너에서 시작하므로,
환경의 setup script에 이 저장소의 `install.sh` 실행을 넣어 두면 모든 세션에서 자동으로 켜집니다.

## 직접 실행

```bash
python3 review.py 보고서.docx 모델.xlsx --context "원래 요청 내용"   # 함께 묶어 파일 간 불일치까지 검토
python3 review.py a.docx b.docx --separately                       # 파일별로 따로 검토
python3 review.py 보고서.docx --dry-run                     # API 호출 없이 검토자에게 보낼 내용 확인
echo "이메일 초안" | python3 review.py - --name "이메일" --context "..."
python3 hooks/guard.py skip 임시파일.py                      # 중간 산출물은 검토 제외
```

종료 코드: `0` 통과, `2` 수정 필요(치명·중요 문제 발견), `1` 실행 오류.
검토 보고서는 `$REVIEW_HOME/.reviews/` (기본 `/home/user/.reviews/`)에 저장됩니다.

## 설정 (환경 변수)
| 변수 | 기본값 | 설명 |
|---|---|---|
| `REVIEW_PROVIDERS` | `gemini,claude` | 검토자 시도 순서 (`openai`, `gemini`, `claude`) |
| `REVIEW_GEMINI_MODELS` | `gemini-flash-latest,gemini-flash-lite-latest` | Gemini 모델 시도 순서. 무료 등급에서는 Pro 모델을 쓸 수 없음. 유료 결제 시 `gemini-pro-latest`를 앞에 추가 |
| `REVIEW_OPENAI_MODELS` | `gpt-5.5,gpt-5.4` | OpenAI 모델 시도 순서 |
| `REVIEW_CLAUDE_MODEL` | (CLI 기본값) | Claude 검토자 모델 |
| `REVIEW_HOME` | `/home/user` | 결과물을 찾고 보고서를 저장할 폴더 |
| `REVIEW_MAX_CHARS` | `250000` | 검토자에게 보낼 최대 글자 수 |
| `REVIEW_API_KEY_OVERRIDE` | (없음) | Gemini/OpenAI 키를 직접 넣을 때. 프록시가 키를 넣어주는 Claude Code 클라우드 환경이면 필요 없음 |

## API 키 (Claude Code 클라우드 환경)
환경 설정의 네트워크 비밀값(network secrets)에 등록하면 프록시가 요청에 자동으로 붙입니다.
- Gemini: 호스트 `generativelanguage.googleapis.com`, `Authorization: Bearer <키>` (https://aistudio.google.com/apikey 에서 발급)
- OpenAI: 호스트 `api.openai.com`, `Authorization: Bearer <키>`

Gemini 무료 등급은 입력 내용이 Google의 모델 개선에 쓰일 수 있습니다. 민감한 자료에는 `REVIEW_PROVIDERS=claude`를 쓰세요.

## 지원 형식
docx, pdf, xlsx/xlsm(수식과 계산값 함께), pptx(표, 차트 데이터, 발표자 노트), md/txt/html/csv/json, 주요 프로그래밍 언어 소스 코드.
