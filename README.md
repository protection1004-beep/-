# 2중 확인 시스템 (GPT 교차검증)

Claude가 만든 결과물(문서, 엑셀·재무모델, 프레젠테이션, 코드)을 OpenAI 모델이 독립적으로 다시 검토하는 시스템입니다.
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
python3 review.py 보고서.docx 모델.xlsx --context "원래 요청 내용"
python3 review.py 보고서.docx --dry-run                     # API 호출 없이 검토자에게 보낼 내용 확인
echo "이메일 초안" | python3 review.py - --name "이메일" --context "..."
python3 hooks/guard.py skip 임시파일.py                      # 중간 산출물은 검토 제외
```

종료 코드: `0` 통과, `2` 수정 필요(치명·중요 문제 발견), `1` 실행 오류.
검토 보고서는 `$REVIEW_HOME/.reviews/` (기본 `/home/user/.reviews/`)에 저장됩니다.

## 설정 (환경 변수)
| 변수 | 기본값 | 설명 |
|---|---|---|
| `REVIEW_MODEL` | `gpt-5.5` | 검토 모델 (실패하면 gpt-5.4, gpt-4.1 순서로 시도) |
| `REVIEW_HOME` | `/home/user` | 결과물을 찾고 보고서를 저장할 폴더 |
| `REVIEW_MAX_CHARS` | `250000` | 검토자에게 보낼 최대 글자 수 |
| `OPENAI_API_KEY` | (없음) | 프록시가 키를 넣어주는 환경이면 필요 없음 |

## 지원 형식
docx, pdf, xlsx/xlsm(수식과 계산값 함께), pptx(표, 차트 데이터, 발표자 노트), md/txt/html/csv/json, 주요 프로그래밍 언어 소스 코드.
