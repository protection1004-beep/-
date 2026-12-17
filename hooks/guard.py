#!/usr/bin/env python3
"""
2중 확인 강제 훅.

  guard.py baseline : SessionStart 훅. 세션 시작 시점의 파일들을 기준선으로 기록
                      (사용자가 올린 원본 파일은 검토 대상에서 제외하기 위함)
  guard.py check    : Stop 훅. 세션 중 새로 만들거나 바꾼 결과물 중
                      현재 내용 그대로 검토받지 않은 파일이 있으면 응답 종료를 막고
                      검토를 실행하라고 지시한다.
"""
import hashlib
import json
import os
import sys
from pathlib import Path

HOME = Path(os.environ.get("REVIEW_HOME", "/home/user"))
REVIEW_DIR = HOME / ".reviews"
LOG_FILE = REVIEW_DIR / "log.json"
BASELINE_FILE = REVIEW_DIR / "baseline.json"
SKIP_FILE = REVIEW_DIR / "skip.json"   # 검토 제외로 지정된 파일 (중간 산출물 등)

DELIVERABLE_EXT = {
    ".docx", ".dotx", ".pdf", ".xlsx", ".xlsm", ".xltx", ".pptx", ".potx",
    ".md", ".txt", ".html", ".htm", ".csv", ".tsv",
    ".py", ".js", ".ts", ".tsx", ".jsx", ".java", ".go", ".rs", ".c", ".cpp", ".h",
    ".cs", ".rb", ".php", ".swift", ".kt", ".sql", ".sh", ".r", ".scala",
}
SYSTEM_DIR = Path(__file__).resolve().parent.parent
SKIP_DIRS = {".reviews", ".git", "node_modules", "__pycache__",
             ".venv", "venv", "dist", "build", ".next", ".cache"}
MAX_FILES = 5000


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def scan():
    found = {}
    for root, dirs, files in os.walk(HOME):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and not d.startswith(".")
                   and (Path(root) / d).resolve() != SYSTEM_DIR]
        for fn in files:
            p = Path(root) / fn
            if fn.startswith(".") or fn.startswith("~$") or p.suffix.lower() not in DELIVERABLE_EXT:
                continue
            try:
                found[str(p)] = sha256(p)
            except OSError:
                continue
            if len(found) >= MAX_FILES:
                return found
    return found


def load(path: Path):
    try:
        return json.loads(path.read_text())
    except Exception:
        return {}


def baseline():
    REVIEW_DIR.mkdir(parents=True, exist_ok=True)
    BASELINE_FILE.write_text(json.dumps(scan(), indent=2))


def check():
    try:
        hook_input = json.load(sys.stdin)
    except Exception:
        hook_input = {}
    # 이미 한 번 막았는데도 다시 멈추려 하면 무한 반복을 막기 위해 통과시킨다
    if hook_input.get("stop_hook_active"):
        return

    base, log, skip = load(BASELINE_FILE), load(LOG_FILE), load(SKIP_FILE)
    pending = []
    for path, digest in scan().items():
        if base.get(path) == digest:          # 세션 시작 전부터 있던 그대로의 파일
            continue
        if skip.get(path) == digest:          # 사용자가/Claude가 검토 제외로 지정
            continue
        if log.get(path, {}).get("sha256") == digest:  # 현재 내용으로 검토 완료
            continue
        pending.append(path)

    if not pending:
        return
    reason = (
        "[2중 확인 시스템] 아래 결과물이 GPT 교차검증을 받지 않았거나, 검토 후 내용이 바뀌었습니다:\n"
        + "\n".join(f"  - {p}" for p in pending[:20])
        + "\n\n사용자에게 전달하기 전에 다음을 실행하세요:\n"
        f'  python3 {SYSTEM_DIR}/review.py <파일들> --context "<사용자의 원래 요청 요약>"\n'
        "FAIL이면 문제를 수정하고 다시 검토한 뒤, 검토 결과(판정·주요 지적·수정 내역)를 사용자에게 보고하세요.\n"
        "최종 결과물이 아닌 중간 파일이면 다음으로 검토 제외 처리하세요:\n"
        f"  python3 {SYSTEM_DIR}/hooks/guard.py skip <파일>"
    )
    print(json.dumps({"decision": "block", "reason": reason}, ensure_ascii=False))


def skip(paths):
    REVIEW_DIR.mkdir(parents=True, exist_ok=True)
    data = load(SKIP_FILE)
    for p in paths:
        rp = Path(p).resolve()
        if rp.exists():
            data[str(rp)] = sha256(rp)
            print(f"검토 제외: {rp}")
    SKIP_FILE.write_text(json.dumps(data, indent=2))


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "check"
    if cmd == "baseline":
        baseline()
    elif cmd == "skip":
        skip(sys.argv[2:])
    else:
        check()
