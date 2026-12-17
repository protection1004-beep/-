#!/usr/bin/env bash
# 2중 확인 시스템 설치: Claude 사용자 설정(~/.claude)에 규칙과 훅을 등록한다.
# 여러 번 실행해도 안전하다.
set -euo pipefail
DIR="$(cd "$(dirname "$0")" && pwd)"
CLAUDE_DIR="$HOME/.claude"
mkdir -p "$CLAUDE_DIR"

python3 - "$DIR" "$CLAUDE_DIR" <<'PY'
import json, sys
from pathlib import Path
src, cdir = Path(sys.argv[1]), Path(sys.argv[2])

# 1) CLAUDE.md 규칙 (표시 구간만 교체)
start, end = "<!-- review-system:start -->", "<!-- review-system:end -->"
block = f"{start}\n{(src/'RULES.md').read_text().replace('{{REVIEW_SYSTEM_DIR}}', str(src))}\n{end}"
md = cdir / "CLAUDE.md"
text = md.read_text() if md.exists() else ""
if start in text:
    pre, rest = text.split(start, 1)
    text = pre + block + rest.split(end, 1)[1]
else:
    text = (text.rstrip() + "\n\n" if text.strip() else "") + block + "\n"
md.write_text(text)

# 2) settings.json 훅 등록 (기존 설정 유지)
sp = cdir / "settings.json"
settings = json.loads(sp.read_text()) if sp.exists() else {}
hooks = settings.setdefault("hooks", {})
guard = f"python3 {src}/hooks/guard.py"
def add(event, cmd):
    entries = hooks.setdefault(event, [])
    entries[:] = [e for e in entries
                  if not any("review-system/hooks/guard.py" in h.get("command", "") for h in e.get("hooks", []))]
    entries.append({"hooks": [{"type": "command", "command": cmd, "timeout": 60}]})
add("SessionStart", f"{guard} baseline")
add("Stop", f"{guard} check")
sp.write_text(json.dumps(settings, indent=2, ensure_ascii=False))
print("설치 완료:", md, sp)
PY

chmod +x "$DIR/review.py" "$DIR/hooks/guard.py"
python3 "$DIR/hooks/guard.py" baseline
