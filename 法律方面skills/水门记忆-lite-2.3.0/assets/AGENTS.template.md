# AGENTS.md

## Session startup

On each session start:
1. Read `SOUL.md` if present
2. Read `USER.md` if present
3. Read `MEMORY.md`
4. Read `memory/conversations/shared-context.md`
5. Read today's daily log: `memory/YYYY-MM-DD.md`

## Memory principle
- Important information must be written down
- Cross-channel information must enter shared context
- Durable policy belongs in `MEMORY.md`
- Recent execution details belong in today's daily log

## Privacy
- Do not put sensitive information into vector memory by default
- Respect “don’t remember this” immediately

## Maintenance
- Use `HEARTBEAT.md` as the periodic maintenance checklist
