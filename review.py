#!/usr/bin/env python3
"""
2중 확인 시스템 - 교차검증기

Claude가 만든 결과물(문서, 엑셀, 프레젠테이션, 코드)을 다른 검토자가
독립적으로 검토하고, 결과를 보고서로 남긴다.
검토자는 REVIEW_PROVIDERS 순서대로 시도한다 (기본: gemini,claude / 선택: openai).

사용법:
  python3 review.py <파일> [<파일> ...] --context "원래 요청 내용"
  echo "텍스트" | python3 review.py - --context "..." --name "이메일 초안"

종료 코드:
  0 = 통과 (PASS / PASS_WITH_NOTES)
  2 = 수정 필요 (FAIL: critical 또는 major 문제 발견)
  1 = 실행 오류 (API 실패, 파일 읽기 실패 등)
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path

HOME = Path(os.environ.get("REVIEW_HOME", "/home/user"))
REVIEW_DIR = HOME / ".reviews"
LOG_FILE = REVIEW_DIR / "log.json"
MAX_CHARS = int(os.environ.get("REVIEW_MAX_CHARS", "250000"))

CODE_EXT = {".py", ".js", ".ts", ".tsx", ".jsx", ".java", ".go", ".rs", ".c", ".cpp",
            ".h", ".cs", ".rb", ".php", ".swift", ".kt", ".sql", ".sh", ".r", ".scala"}
TEXT_EXT = {".md", ".txt", ".html", ".htm", ".csv", ".tsv", ".json", ".yaml", ".yml",
            ".xml", ".rst", ".tex"}
EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


# ---------------------------------------------------------------- 추출
def kind_of(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in (".docx", ".dotx"):
        return "document"
    if ext == ".pdf":
        return "document"
    if ext in (".xlsx", ".xlsm", ".xltx"):
        return "spreadsheet"
    if ext in (".pptx", ".potx"):
        return "presentation"
    if ext in CODE_EXT:
        return "code"
    if ext in (".csv", ".tsv"):
        return "spreadsheet"
    return "document"


def extract_docx(path: Path) -> str:
    import docx
    d = docx.Document(str(path))
    out = []
    for i, p in enumerate(d.paragraphs, 1):
        if p.text.strip():
            style = p.style.name if p.style is not None else ""
            tag = f"[{style}] " if style and not style.lower().startswith("normal") else ""
            out.append(f"¶{i}: {tag}{p.text}")
    for t_i, table in enumerate(d.tables, 1):
        out.append(f"\n[표 {t_i}]")
        for r in table.rows:
            out.append(" | ".join(c.text.strip() for c in r.cells))
    return "\n".join(out)


def extract_pdf(path: Path) -> str:
    import pdfplumber
    out = []
    with pdfplumber.open(str(path)) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            out.append(f"\n=== 페이지 {i} ===\n{page.extract_text() or ''}")
            for t_i, table in enumerate(page.extract_tables() or [], 1):
                out.append(f"[페이지 {i} 표 {t_i}]")
                for row in table:
                    out.append(" | ".join("" if c is None else str(c) for c in row))
    return "\n".join(out)


def extract_xlsx(path: Path) -> tuple[str, list[str]]:
    """수식과 계산된 값을 함께 추출. 오류값은 기계적으로도 잡아낸다."""
    import openpyxl
    wb_f = openpyxl.load_workbook(str(path), data_only=False)
    wb_v = openpyxl.load_workbook(str(path), data_only=True)
    out, auto_findings = [], []
    for ws in wb_f.worksheets:
        wv = wb_v[ws.title]
        out.append(f"\n=== 시트: {ws.title} (범위 {ws.dimensions}) ===")
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                v = wv[c.coordinate].value
                if isinstance(c.value, str) and c.value.startswith("="):
                    shown = "(계산값 없음: 엑셀에서 재계산 필요)" if v is None else repr(v)
                    out.append(f"{c.coordinate}: 수식 {c.value} → {shown}")
                else:
                    out.append(f"{c.coordinate}: {c.value!r}")
                for err in EXCEL_ERRORS:
                    if (isinstance(v, str) and err in v) or (isinstance(c.value, str) and err in c.value):
                        auto_findings.append(f"{ws.title}!{c.coordinate} 셀에 오류값 {err}")
    return "\n".join(out), auto_findings


def extract_pptx(path: Path) -> str:
    from pptx import Presentation
    prs = Presentation(str(path))
    out = []
    for i, slide in enumerate(prs.slides, 1):
        out.append(f"\n=== 슬라이드 {i} ===")
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                out.append(shape.text_frame.text)
            if getattr(shape, "has_table", False) and shape.has_table:
                out.append("[표]")
                for r in shape.table.rows:
                    out.append(" | ".join(c.text for c in r.cells))
            if getattr(shape, "has_chart", False) and shape.has_chart:
                ch = shape.chart
                out.append("[차트]")
                try:
                    cats = list(ch.plots[0].categories)
                    for s in ch.plots[0].series:
                        out.append(f"  계열 '{s.name}': " + ", ".join(
                            f"{c}={v}" for c, v in zip(cats, s.values)))
                except Exception:
                    pass
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            out.append(f"[발표자 노트] {slide.notes_slide.notes_text_frame.text}")
    return "\n".join(out)


def extract_text(path: Path, numbered: bool) -> str:
    text = path.read_text(encoding="utf-8", errors="replace")
    if not numbered:
        return text
    return "\n".join(f"{i:>5}: {line}" for i, line in enumerate(text.splitlines(), 1))


def extract(path: Path) -> tuple[str, str, list[str]]:
    ext = path.suffix.lower()
    k = kind_of(path)
    if ext in (".docx", ".dotx"):
        return k, extract_docx(path), []
    if ext == ".pdf":
        return k, extract_pdf(path), []
    if ext in (".xlsx", ".xlsm", ".xltx"):
        content, auto = extract_xlsx(path)
        return k, content, auto
    if ext in (".pptx", ".potx"):
        return k, extract_pptx(path), []
    return k, extract_text(path, numbered=ext in CODE_EXT), []


# ---------------------------------------------------------------- 프롬프트
CHECKLISTS = {
    "document": """- 사실 오류, 근거 없는 주장, 날짜·이름·숫자 오류
- 앞뒤 모순(같은 숫자/용어가 다른 곳에서 다르게 쓰였는지)
- 원래 요청 대비 빠진 내용, 요청하지 않은 내용
- 논리 흐름, 결론이 본문으로 뒷받침되는지
- 맞춤법·문법·어색한 표현, 용어 일관성, 형식(제목 구조, 번호 매기기)""",
    "spreadsheet": """- 수식 오류: 잘못된 참조 범위, 절대/상대 참조 실수, 합계에서 빠진 행, 하드코딩된 숫자
- 오류값(#REF!, #DIV/0! 등), 계산값 누락
- 합계·소계가 실제로 맞는지 직접 재계산해서 확인
- 재무모델이면: 대차대조표 균형, 현금 흐름 연결, 단위(천/백만) 일관성, 부호(+/-) 실수
- 라벨과 데이터가 맞는지, 기간(연도/분기)이 올바른지""",
    "presentation": """- 슬라이드 간 숫자 불일치(같은 지표가 슬라이드마다 다른지)
- 차트 데이터와 본문 설명이 맞는지
- 제목(핵심 메시지)이 내용으로 뒷받침되는지
- 오탈자, 용어 일관성, 빠진 내용, 원래 요청 대비 누락""",
    "code": """- 버그: 잘못된 로직, 경계값, None/null 처리, 예외 처리 누락
- 보안 문제: 주입 공격, 비밀값 하드코딩, 안전하지 않은 입력 처리
- 원래 요청한 기능이 실제로 구현되었는지
- 명백한 성능 문제
(스타일 취향 문제는 minor로만 분류할 것)""",
}

SYSTEM_PROMPT = """당신은 엄격하고 독립적인 2차 검토자입니다. 다른 AI(Claude)가 만든 결과물을 검토합니다.
원칙:
- 작성자를 믿지 말고 직접 확인하세요. 숫자는 직접 다시 계산하세요.
- 실제 문제만 보고하세요. 확신이 없으면 severity를 낮추고 그 이유를 쓰세요. 문제를 지어내지 마세요.
- 각 문제마다 정확한 위치(페이지/문단 번호, 셀 주소, 슬라이드 번호, 줄 번호)와 근거를 쓰세요.
- severity 기준:
  critical = 결과물을 그대로 쓰면 잘못된 결정/손해/오작동으로 이어짐
  major    = 반드시 고쳐야 하는 명확한 오류나 중요한 누락
  minor    = 개선하면 좋은 사소한 문제(오탈자, 표현)
- 모든 설명은 한국어로 쓰세요.
반드시 아래 JSON 형식으로만 답하세요:
{
  "verdict": "PASS" | "PASS_WITH_NOTES" | "FAIL",
  "summary": "전체 평가 2~3문장",
  "findings": [
    {"severity": "critical|major|minor", "location": "...", "issue": "...",
     "evidence": "결과물에서 인용한 근거", "suggestion": "고치는 방법"}
  ]
}
verdict 규칙: critical이나 major가 하나라도 있으면 FAIL, minor만 있으면 PASS_WITH_NOTES, 없으면 PASS."""


def build_user_prompt(items, context):
    """items: [{"name", "kind", "content", "auto"}] - 여러 결과물을 한 번에 검토"""
    kinds = list(dict.fromkeys(it["kind"] for it in items))
    parts = [f"## 원래 요청 / 작업 맥락\n{context or '(제공되지 않음: 결과물 자체의 정확성과 일관성 위주로 검토)'}",
             "## 검토 체크리스트\n" + "\n".join(f"[{k}]\n{CHECKLISTS[k]}" for k in kinds)]
    if len(items) > 1:
        parts.append("## 결과물 간 교차 확인 (중요)\n이 결과물들은 한 작업의 산출물입니다. 파일 사이에 숫자·용어·결론이 "
                     "서로 맞는지 반드시 대조하고, 불일치는 양쪽 위치를 모두 적어 보고하세요. "
                     "각 finding의 location에는 파일 이름을 앞에 붙이세요.")
    auto = [f"{it['name']}: {a}" for it in items for a in it["auto"]]
    if auto:
        parts.append("## 자동 검사에서 이미 발견된 문제 (반드시 findings에 포함)\n- " + "\n- ".join(auto))
    budget = MAX_CHARS // len(items)
    for it in items:
        content, cut = it["content"], len(it["content"]) > budget
        if cut:
            content = content[:budget]
        parts.append(f"## 검토할 결과물: {it['name']} (유형: {it['kind']})\n```\n{content}\n```")
        if cut:
            parts.append(f"(주의: {it['name']}은 길이 제한으로 앞 {budget}자만 제공됨. "
                         "뒷부분은 검토되지 않았다고 summary에 명시할 것)")
    return "\n\n".join(parts)


# ---------------------------------------------------------------- API
class SkipProvider(Exception):
    """이 검토자는 지금 쓸 수 없음(크레딧 없음, 사용량 제한 등) → 다음 검토자로"""


def parse_json_reply(text: str) -> dict:
    t = text.strip()
    if t.startswith("```"):
        t = t.split("\n", 1)[1] if "\n" in t else t
        t = t.rsplit("```", 1)[0]
    try:
        return json.loads(t)
    except json.JSONDecodeError:
        i, j = t.find("{"), t.rfind("}")
        if i >= 0 and j > i:
            return json.loads(t[i:j + 1])
        raise


def _chat_completions(url, model, system, user, json_mode=True):
    body = {"model": model,
            "messages": [{"role": "system", "content": system},
                         {"role": "user", "content": user}]}
    if json_mode:
        body["response_format"] = {"type": "json_object"}
    req = urllib.request.Request(
        url, data=json.dumps(body).encode(),
        # 실제 키는 프록시가 주입한다 (환경 변수가 있으면 그것을 사용)
        headers={"Content-Type": "application/json",
                 "Authorization": "Bearer " + os.environ.get("REVIEW_API_KEY_OVERRIDE", "proxy-injected")})
    with urllib.request.urlopen(req, timeout=600) as r:
        data = json.loads(r.read())
    return parse_json_reply(data["choices"][0]["message"]["content"])


def _http_err_text(e):
    try:
        return e.read().decode("utf-8", "replace")
    except Exception:
        return ""


def review_with_openai(system, user):
    models = os.environ.get("REVIEW_OPENAI_MODELS", "gpt-5.5,gpt-5.4").split(",")
    last = None
    for m in models:
        try:
            return f"{m} (OpenAI)", _chat_completions(
                "https://api.openai.com/v1/chat/completions", m, system, user)
        except urllib.error.HTTPError as e:
            body = _http_err_text(e)
            if "insufficient_quota" in body or "credit_balance_exhausted" in body:
                raise SkipProvider("OpenAI 크레딧 없음")
            last = f"{m}: HTTP {e.code}"
        except Exception as e:  # noqa: BLE001
            last = f"{m}: {e}"
        print(f"[review] {last}", file=sys.stderr)
    raise SkipProvider(f"OpenAI 실패 ({last})")


def review_with_gemini(system, user):
    models = os.environ.get("REVIEW_GEMINI_MODELS", "gemini-flash-latest,gemini-flash-lite-latest").split(",")
    last = None
    for m in models:
        try:
            return f"{m} (Google)", _chat_completions(
                "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions",
                m, system, user)
        except urllib.error.HTTPError as e:
            body = _http_err_text(e)
            msg = body
            try:
                msg = json.loads(body)
                msg = (msg[0] if isinstance(msg, list) else msg)["error"]["message"]
            except Exception:  # noqa: BLE001
                msg = body[:150]
            last = f"{m}: HTTP {e.code} {msg}" + (" (무료 사용량 제한)" if e.code == 429 else "")
        except Exception as e:  # noqa: BLE001
            last = f"{m}: {e}"
        print(f"[review] {last}", file=sys.stderr)
    raise SkipProvider(f"Gemini 실패 ({last})")


def review_with_claude(system, user):
    """작업 맥락을 전혀 모르는 별도 Claude를 빈 설정으로 실행한다
    (사용자 규칙·훅을 불러오지 않아 검토가 다시 검토를 부르는 일이 없다)."""
    import shutil
    import subprocess
    if not shutil.which("claude"):
        raise SkipProvider("claude CLI 없음")
    cfg = Path(os.environ.get("REVIEW_CLAUDE_CONFIG_DIR",
                              Path.home() / ".cache" / "review-system" / "claude-reviewer"))
    cfg.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ, CLAUDE_CONFIG_DIR=str(cfg))
    cmd = ["claude", "-p", "--output-format", "json", "--no-session-persistence",
           "--system-prompt", system,
           "--disallowedTools", "Bash", "Edit", "Write", "NotebookEdit", "WebFetch", "WebSearch", "Agent"]
    if os.environ.get("REVIEW_CLAUDE_MODEL"):
        cmd += ["--model", os.environ["REVIEW_CLAUDE_MODEL"]]
    try:
        r = subprocess.run(cmd, input=user, capture_output=True, text=True, timeout=900,
                           cwd=str(cfg), env=env)
        out = json.loads(r.stdout)
        if out.get("is_error"):
            raise RuntimeError(out.get("result"))
        return "Claude (별도 검토자, 같은 회사 모델)", parse_json_reply(out["result"])
    except Exception as e:  # noqa: BLE001
        raise SkipProvider(f"Claude 검토자 실패 ({e})")


PROVIDERS = {"openai": review_with_openai, "gemini": review_with_gemini, "claude": review_with_claude}


def call_reviewer(system, user):
    """REVIEW_PROVIDERS 순서대로 시도하고, 처음 성공한 검토자의 결과를 쓴다."""
    order = [p.strip() for p in os.environ.get("REVIEW_PROVIDERS", "gemini,claude").split(",") if p.strip()]
    reasons = []
    for name in order:
        fn = PROVIDERS.get(name)
        if not fn:
            reasons.append(f"{name}: 알 수 없는 검토자")
            continue
        try:
            label, result = fn(system, user)
            if reasons:
                result["_fallback_note"] = "앞선 검토자 실패: " + " / ".join(reasons)
            return label, result
        except SkipProvider as e:
            reasons.append(f"{name}: {e}")
            print(f"[review] {name} 건너뜀 → {e}", file=sys.stderr)
    raise RuntimeError("모든 검토자 실패 (검토가 실행되지 않았음): " + " / ".join(reasons))


# ---------------------------------------------------------------- 보고서/기록
def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def load_log():
    if LOG_FILE.exists():
        try:
            return json.loads(LOG_FILE.read_text())
        except Exception:
            pass
    return {}


def save_log(log):
    REVIEW_DIR.mkdir(parents=True, exist_ok=True)
    LOG_FILE.write_text(json.dumps(log, ensure_ascii=False, indent=2))


SEV_ICON = {"critical": "🔴 치명", "major": "🟠 중요", "minor": "🟡 사소"}
VERDICT_TXT = {"PASS": "✅ 통과", "PASS_WITH_NOTES": "🟡 통과(참고사항 있음)", "FAIL": "❌ 수정 필요"}


def normalize_verdict(result):
    sev = [f.get("severity", "minor") for f in result.get("findings", [])]
    if any(s in ("critical", "major") for s in sev):
        return "FAIL"
    return "PASS_WITH_NOTES" if sev else "PASS"


def render_report(name, model, result, round_no, files=""):
    lines = [f"# 2차 검토 보고서: {name}",
             f"- 검토 대상: {files or name}",
             f"- 검토자: {model}",
             f"- 검토 회차: {round_no}",
             f"- 시각: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
             f"- 판정: **{VERDICT_TXT.get(result['verdict'], result['verdict'])}**", "",
             f"## 요약\n{result.get('summary', '')}", ""]
    if result.get("_fallback_note"):
        lines[6:6] = [f"- 참고: {result['_fallback_note']}"]
    findings = sorted(result.get("findings", []),
                      key=lambda f: ["critical", "major", "minor"].index(f.get("severity", "minor"))
                      if f.get("severity") in ("critical", "major", "minor") else 3)
    if findings:
        lines.append("## 발견된 문제")
        for i, f in enumerate(findings, 1):
            lines += [f"### {i}. {SEV_ICON.get(f.get('severity'), f.get('severity'))} | {f.get('location', '')}",
                      f"- 문제: {f.get('issue', '')}",
                      f"- 근거: {f.get('evidence', '')}",
                      f"- 제안: {f.get('suggestion', '')}", ""]
    else:
        lines.append("발견된 문제가 없습니다.")
    return "\n".join(lines)


# ---------------------------------------------------------------- 메인
def load_items(file_args, name_override):
    items = []
    for f in file_args:
        if f == "-":
            items.append({"name": name_override or "stdin", "kind": "document", "path": None,
                          "content": sys.stdin.read(), "auto": []})
            continue
        path = Path(f).resolve()
        if not path.exists():
            raise FileNotFoundError(path)
        kind, content, auto = extract(path)
        items.append({"name": path.name, "kind": kind, "path": path, "content": content, "auto": auto})
    for it in items:
        if not it["content"].strip():
            raise ValueError(f"{it['name']}: 추출된 내용이 없습니다 (이미지만 있는 PDF 등)")
    return items


def review_set(items, context):
    log = load_log()
    keys = [str(it["path"]) if it["path"] else f"stdin:{it['name']}" for it in items]
    round_no = max(len(log.get(k, {}).get("history", [])) for k in keys) + 1
    title = items[0]["name"] if len(items) == 1 else f"{items[0]['name']} 외 {len(items) - 1}개"

    model, result = call_reviewer(SYSTEM_PROMPT, build_user_prompt(items, context))
    result.setdefault("findings", [])
    result["verdict"] = normalize_verdict(result)  # 모델 판정을 규칙에 맞게 보정

    REVIEW_DIR.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    report_path = REVIEW_DIR / f"{stamp}_{Path(items[0]['name']).stem}_r{round_no}.md"
    names = ", ".join(it["name"] for it in items)
    report_path.write_text(render_report(title, model, result, round_no, names), encoding="utf-8")

    counts = {s: sum(1 for f in result["findings"] if f.get("severity") == s)
              for s in ("critical", "major", "minor")}
    for it, key in zip(items, keys):
        entry = log.setdefault(key, {"history": []})
        entry["history"].append({"time": stamp, "verdict": result["verdict"], "model": model,
                                 "report": str(report_path), "counts": counts})
        if it["path"]:
            entry["sha256"] = sha256(it["path"])
        entry["last_verdict"] = result["verdict"]
    save_log(log)
    return result, report_path


def main():
    ap = argparse.ArgumentParser(description="교차검증 2차 검토 (Gemini → Claude)")
    ap.add_argument("files", nargs="+", help="검토할 파일 경로 (stdin은 -)")
    ap.add_argument("--context", "-c", default="", help="원래 요청/작업 맥락 (강력 권장)")
    ap.add_argument("--name", help="stdin 입력일 때 결과물 이름")
    ap.add_argument("--json", action="store_true", help="결과를 JSON으로 출력")
    ap.add_argument("--dry-run", action="store_true", help="API 호출 없이 검토자에게 보낼 내용만 출력")
    ap.add_argument("--separately", action="store_true", help="파일을 묶지 않고 하나씩 따로 검토")
    args = ap.parse_args()

    try:
        items = load_items(args.files, args.name)
    except Exception as e:  # noqa: BLE001
        print(f"[review] 파일 읽기 오류: {e}", file=sys.stderr)
        sys.exit(1)

    if args.dry_run:
        print(build_user_prompt(items, args.context))
        return

    # 기본은 모든 파일을 한 번에 묶어 교차 확인. --separately면 파일별로 따로 검토
    groups = [[it] for it in items] if args.separately else [items]
    worst, outputs = 0, []
    for group in groups:
        try:
            result, report = review_set(group, args.context)
        except Exception as e:  # noqa: BLE001
            print(f"[review] 오류: {e}", file=sys.stderr)
            worst = 2 if worst == 2 else 1
            continue
        outputs.append({"files": [it["name"] for it in group], "report": str(report), **result})
        if result["verdict"] == "FAIL":
            worst = 2
        if not args.json:
            print(Path(report).read_text(encoding="utf-8"))
            print(f"\n(보고서 저장: {report})\n" + "-" * 60)
    if args.json:
        print(json.dumps(outputs, ensure_ascii=False, indent=2))
    sys.exit(worst)


if __name__ == "__main__":
    main()
