# HEARTBEAT.md

## Frequency
- Base heartbeat: every 15 minutes

## Memory Maintenance Checklist

### Automatic Threshold Checks (v2.3)
Run `python3 ~/.openclaw/skills/water-squad-memory/scripts/check_memory_thresholds.py` to:

1. **Check shared-context.md**
   - Threshold: > 50 entries
   - Action: Auto-archive oldest entries to shared-context-history.md
   - Keep: Most recent 50 entries

2. **Check MEMORY.md**
   - Threshold: > 2000 lines OR > 100 KB
   - Action: Backup and prompt for manual distillation
   - Archive: Full backup to MEMORY-history.md

3. **Check Daily Logs**
   - Threshold: > 500 lines OR > 50 KB
   - Action: Auto-create new log file (YYYY-MM-DD+1.md)
   - Preserve: Original log with threshold note

### Manual Review Tasks
- Read `memory/conversations/shared-context.md` (loaded automatically)
- Write at least one meaningful note into today's daily log when needed
- Check whether recent daily-log items should be distilled into `MEMORY.md`
- Review cross-channel information in shared context (keep ≤ 50 entries)

## Maintenance Rules
- Small issues: fix quietly (use the auto-check script)
- Only surface issues to the user when they affect outcomes, require decisions, or carry risk
- Auto-archive is safe; manual distillation of MEMORY.md requires human judgment

## Quick Commands
```bash
# Check all thresholds (dry-run, preview only)
python3 ~/.openclaw/skills/water-squad-memory/scripts/check_memory_thresholds.py --dry-run

# Execute maintenance (backup + archive + rotate as needed)
python3 ~/.openclaw/skills/water-squad-memory/scripts/check_memory_thresholds.py
```

## Session Startup
On each heartbeat or session start, consider running the threshold check if you haven't in the last few hours.
