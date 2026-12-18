#!/bin/bash
# PreToolUse 훅.  MODE=observe: 기록만 한다.  MODE=block: 거부한다.
# 대상: (1) 전사 공유 명령 share_dashboard  (2) 데이터 엑셀을 git 에 올리는 명령
MODE="block"
INPUT=$(cat)
CMD=$(echo "$INPUT" | jq -r '.tool_input.command // ""')
WHO=$(echo "$INPUT" | jq -r '.agent_type // "main"')
DIR="${CLAUDE_PROJECT_DIR:-.}"; LOG="$DIR/week3/runs/hook.log"; mkdir -p "$DIR/week3/runs"
REASON=""
if echo "$CMD" | grep -q "share_dashboard"; then REASON="공유는 사람이 메인 대화에서 직접 승인해야 합니다."; fi
if echo "$CMD" | grep -Eq "git (add|commit)" && echo "$CMD" | grep -q "\.xlsx"; then REASON="데이터 엑셀(.xlsx)은 저장소에 올리지 않습니다."; fi
if [ -n "$REASON" ]; then
  if [ "$MODE" = "block" ]; then
    echo "$(date -u +%FT%TZ) DENY $WHO $CMD" >> "$LOG"
    jq -n --arg r "$REASON" '{hookSpecificOutput:{hookEventName:"PreToolUse",permissionDecision:"deny",permissionDecisionReason:$r}}'
  else
    echo "$(date -u +%FT%TZ) SEEN $WHO $CMD" >> "$LOG"
  fi
fi
