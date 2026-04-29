# Memory Model

## Purpose
This reference defines the single-agent memory architecture used by `water-squad-memory`.

## Layers

### 1. Long-term memory
File: `MEMORY.md`

Store:
- durable user preferences
- important facts
- repeated corrections that became policy
- ongoing project background
- durable workflow rules

Characteristics:
- curated
- stable
- human-readable
- should stay compact and high-signal

### 2. Daily working memory
File: `memory/YYYY-MM-DD.md`

Store:
- what happened today
- maintenance actions
- bug / fix records
- progress notes
- channel events worth keeping

Characteristics:
- rawer than `MEMORY.md`
- higher volume
- source material for distillation

### 3. Cross-channel shared memory
File: `memory/conversations/shared-context.md`

Store:
- rules that must survive channel switching
- recent important summaries
- user corrections that matter across surfaces
- active context likely to recur soon

Characteristics:
- shared explicit layer
- should be trimmed regularly
- not meant to become a giant archive

## Source-of-truth rule
When there is a conflict:
1. explicit file memory beats implicit recollection
2. `MEMORY.md` beats temporary conversation context for durable policy
3. current daily log beats vague assumptions about “today’s work”

## Distillation rule
Move information upward over time:
- conversation → daily log
- repeated / durable daily log items → `MEMORY.md`
- cross-channel items → `shared-context.md`

## Writing heuristics

### Put it in MEMORY.md if it is:
- durable
- likely to matter next week
- a stable preference
- a lasting process rule
- a repeated lesson

### Put it in daily log if it is:
- recent
- procedural
- diagnostic
- not yet proven durable
- part of today’s execution trail

### Put it in shared-context if it is:
- needed across channels
- likely to be referenced in another surface
- a correction that should not be re-lost

## Avoid
- dumping full conversations into long-term memory
- storing every small interaction as durable memory
- relying on vector memory for critical coordination
- mixing sensitive information into auto-capture layers by default
