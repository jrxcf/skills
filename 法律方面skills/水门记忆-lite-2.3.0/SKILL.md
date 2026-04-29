---
name: water-squad-memory-lite
description: A lightweight, zero-config memory system for OpenClaw. Uses only file-based storage (no API keys required). Perfect for single-agent deployments that need reliable long-term and short-term memory without external dependencies.
---

# Water Squad Memory Lite

A **zero-configuration**, **file-only** memory system for OpenClaw.

## Features

- ✅ **Zero API keys** - Works out of the box
- ✅ **File-based** - Full control and auditability
- ✅ **Automatic maintenance** - Threshold-based archiving
- ✅ **Heartbeat integration** - Periodic self-checks
- ✅ **Cross-channel ready** - Shared context for multi-channel usage

## What You Get

### Core Files (Auto-created)
```
~/.openclaw/workspace/
├── MEMORY.md                    # Long-term memory (decisions, rules, preferences)
├── AGENTS.md                    # Session startup rules
├── HEARTBEAT.md                 # Periodic maintenance checklist
└── memory/
    ├── YYYY-MM-DD.md           # Daily work logs
    └── conversations/
        └── shared-context.md   # Cross-channel shared memory
```

### Automatic Maintenance

**Threshold-based archiving** (runs during heartbeat):

| File | Threshold | Action |
|------|-----------|--------|
| `shared-context.md` | > 50 entries | Archive oldest to history file |
| `MEMORY.md` | > 2000 lines or > 100KB | Backup + prompt for distillation |
| `daily logs` | > 500 lines or > 50KB | Auto-create new log file |

## Quick Start

```bash
# 1. Install the skill
cp -r water-squad-memory-lite ~/.openclaw/skills/

# 2. Bootstrap memory system
cd ~/.openclaw/workspace
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/bootstrap.py

# 3. Done! Files are created and ready to use
```

## Usage

### Writing Memory

**To MEMORY.md** (long-term):
- User says "记住这个"
- Important decisions or rules
- Recurring corrections become policy
- Durable preferences

**To daily log** (short-term):
- Daily activities
- Task execution details
- Heartbeat check results

**To shared-context.md** (cross-channel):
- Information needed across Feishu/DingTalk/etc
- Rules that must survive channel switches

### Reading Memory

On each session start, automatically loads:
1. `SOUL.md` (if present)
2. `USER.md` (if present)
3. `MEMORY.md`
4. `shared-context.md`
5. Today's daily log

### Maintenance

**Manual check**:
```bash
# Preview what needs maintenance
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/check_thresholds.py --dry-run

# Execute maintenance
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/check_thresholds.py
```

**Automatic** (during heartbeat):
- The HEARTBEAT.md includes threshold checks
- Runs every 15 minutes by default
- Archives old entries quietly

## Privacy

- All data stays in local files
- No external API calls
- Fully auditable and editable
- Easy to backup or migrate

## Upgrading to Pro

If you later want vector memory (semantic search, auto-capture):

```bash
# Install Pro version (includes Lite features)
cp -r water-squad-memory-pro ~/.openclaw/skills/
python3 ~/.openclaw/skills/water-squad-memory-pro/scripts/upgrade_from_lite.py
```

## Files Reference

- `scripts/bootstrap.py` - One-time initialization
- `scripts/check_thresholds.py` - Maintenance automation
- `assets/*.template.md` - Default templates
- `references/memory-model.md` - Architecture details

## License

MIT - Part of the Water Squad project 🌀
