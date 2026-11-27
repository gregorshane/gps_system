# Graph Report - AIBrain  (2026-10-17)

## Corpus Check
- cluster-only mode — file stats not available

## Summary
- 28 nodes · 48 edges · 7 communities (5 shown, 2 thin omitted)
- Extraction: 100% EXTRACTED · 0% INFERRED · 0% AMBIGUOUS
- Token cost: 0 input · 0 output

## Community Hubs (Navigation)
- template.sh
- finish
- hitl-loop.template.sh
- warn
- ask
- block-dangerous-git.sh

## God Nodes (most connected - your core abstractions)
1. `run_wizard()` - 12 edges
2. `finish()` - 5 edges
3. `warn()` - 5 edges
4. `banner()` - 4 edges
5. `_clear()` - 4 edges
6. `stage()` - 3 edges
7. `hitl-loop.template.sh script` - 3 edges
8. `open_url()` - 3 edges
9. `set_secret()` - 3 edges
10. `ask()` - 3 edges

## Surprising Connections (you probably didn't know these)
- `run_wizard()` --calls--> `ask()`  [EXTRACTED]
  .agents/skills/wizard/template.sh → .agents/skills/wizard/template.sh  _Bridges community 0 → community 4_
- `run_wizard()` --calls--> `banner()`  [EXTRACTED]
  .agents/skills/wizard/template.sh → .agents/skills/wizard/template.sh  _Bridges community 0 → community 1_
- `run_wizard()` --calls--> `open_url()`  [EXTRACTED]
  .agents/skills/wizard/template.sh → .agents/skills/wizard/template.sh  _Bridges community 0 → community 3_
- `finish()` --calls--> `warn()`  [EXTRACTED]
  .agents/skills/wizard/template.sh → .agents/skills/wizard/template.sh  _Bridges community 1 → community 3_

## Import Cycles
- None detected.

## Communities (7 total, 2 thin omitted)

### Community 0 - "template.sh"
Cohesion: 0.48
Nodes (5): run_wizard(), say(), template.sh script, step(), write_env()

### Community 1 - "finish"
Cohesion: 0.33
Nodes (6): banner(), _clear(), finish(), note(), pause(), stage()

### Community 2 - "hitl-loop.template.sh"
Cohesion: 0.83
Nodes (3): capture(), hitl-loop.template.sh script, step()

### Community 3 - "warn"
Cohesion: 0.50
Nodes (4): open_url(), set_secret(), set_var(), warn()

### Community 4 - "ask"
Cohesion: 0.67
Nodes (3): ask(), ask_secret(), _existing()

## Knowledge Gaps
- **2 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `run_wizard()` connect `template.sh` to `finish`, `warn`, `ask`?**
  _High betweenness centrality (0.075) - this node is a cross-community bridge._
- **Why does `finish()` connect `finish` to `template.sh`, `warn`?**
  _High betweenness centrality (0.007) - this node is a cross-community bridge._
- **Why does `warn()` connect `warn` to `template.sh`, `finish`?**
  _High betweenness centrality (0.007) - this node is a cross-community bridge._