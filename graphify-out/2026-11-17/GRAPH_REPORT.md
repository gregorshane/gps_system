# Graph Report - AIBrain  (2026-11-17)

## Corpus Check
- 259 files · ~222,107 words
- Verdict: corpus is large enough that graph structure adds value.
- Unclassified: 26 file(s) not represented in the graph (top: (none) 13, .xml 10, .canvas 1)

## Summary
- 1202 nodes · 1701 edges · 157 communities (93 shown, 64 thin omitted)
- Extraction: 100% EXTRACTED · 0% INFERRED · 0% AMBIGUOUS · INFERRED: 1 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Community Hubs (Navigation)
- template.sh
- openpyxl
- hitl-loop.template.sh
- Issue tracker: GitHub
- ask
- Triage
- 📝 ARCH Document Template Guide (Beginner-Friendly)
- teach/SKILL.md
- Process
- 🌧️ Complete Vault Setup & Architecture Guide
- Codebase Design
- During the session
- Weekly Fleet Telemetry PowerPoint Generation Workflow (Five Star & Fleets) — SOP Version 2.0
- HTML Report Format
- Ask Matt
- GPS Out of Route (OFR) Daily Processing Workflow - Five Star (FS)
- Diagnosing Bugs
- Steps
- Test-Driven Development
- Process
- writing-for-agents/SKILL.md
- Steps
- wayfinder/SKILL.md
- Migrate to Shoehorn
- ARCH — AI Context Router
- ARCH — AI Context Router
- Daily Accomplishment Report - 2026-11-05
- Daily Accomplishment Report - 2026-11-06
- Daily Accomplishment Report — <% tp.date.now("YYYY-MM-DD") %>
- Workflow: Daily Accomplishment Reports (DAR)
- Steps
- Scaffold Exercises
- to-spec/SKILL.md
- process_ofr.py
- Daily Accomplishment Report
- Daily Accomplishment Report - 2026-11-09
- ARCH-INITIALIZATION-PROMPT.md
- User & Coding Preferences
- Workflow: AI Development & Mode Discipline
- Process
- <Questionnaire title>
- writing-shape/SKILL.md
- Daily Accomplishment Report
- Workflow: AI Development & Mode Discipline
- ARCH AI Context System Rules
- Incident Log: <% tp.file.title %>
- <% tp.file.title %>
- Feature Spec: <% tp.file.title %>
- Workflow: Session Closeout
- Process
- process_ofr_nov13_15_fs.py
- ADR: <% tp.file.title %>
- Workflow: Knowledge Capture & Synthesis
- Sections
- writing-beats/SKILL.md
- Workflow: Knowledge Capture & Synthesis
- ARCH AI Context System Rules
- Workflow: AI Context Retrieval
- loop-me/SKILL.md
- Reference
- Workflow: AI Context Retrieval
- ARCH Vault Initialization Prompt
- HOST-ENVIRONMENT.md
- chief-of-staff/SKILL.md
- GLOSSARY.md Format
- writing-fragments/SKILL.md
- ARCH — Home Dashboard
- CISCO Overspeeding Daily Auditing & Processing Workflow
- json
- CISCO Out of Route (OFR) Daily Processing Workflow (Vectras Only)
- 2026-11-02 - Daily Out of Route Report.md
- Out of Route (OFR)/README.md
- Overspeeding Reports/README.md
- Daily BAU Reports/README.md
- Weekly Reports/README.md
- Task Monitoring.md
- implement-spec/SKILL.md
- CREDITS.md
- Reports Checklist.md
- Daily Accomplishment Report - 2026-11-10
- re
- os
- xml_etree_elementtree
- openpyxl
- Daily Accomplishment Report - 2026-11-12
- ofr_exemptions.py
- clean_ofr_report.py
- Daily Accomplishment Report - 2026-11-13
- Daily Accomplishment Report - 2026-11-16
- FNLT & BTCI Overspeeding Daily Auditing, Peak Speed & NB/SB Direction Workflow
- process_ofr_nov10_fs.py
- xlrd
- process_ofr_nov11_fs.py
- process_btci_overspeeding_nov14_16.py
- Daily Accomplishment Report - 2026-11-17
- process_ofr_nov15_vec_fs.py
- Workflow: Daily Accomplishment Reports (DAR)
- Workflow: Session Closeout
- process_ofr_nov12_fs.py
- process_ofr_nov16_fs.py
- Shopee 24/7 Price Tracker 🚀
- ARCH — Home Dashboard
- Global System & Coding Preferences
- Global System & Coding Preferences

## God Nodes (most connected - your core abstractions)
1. `run_wizard()` - 12 edges
2. `🌧️ Complete Vault Setup & Architecture Guide` - 12 edges
3. `Steps` - 9 edges
4. `Triage` - 9 edges
5. `ARCH — AI Context Router` - 9 edges
6. `ARCH — AI Context Router` - 9 edges
7. `📝 ARCH Document Template Guide (Beginner-Friendly)` - 9 edges
8. `process_latest_ofr()` - 8 edges
9. `Ask Matt` - 8 edges
10. `Codebase Design` - 8 edges

## Surprising Connections (you probably didn't know these)
- `analyze_peaks_for_date()` --calls--> `map_btci()`  [EXTRACTED]
  scripts/analyze_btci_peaks_direction.py → scripts/test_btci_nov14_16_sim.py
- `run()` --calls--> `map_place_to_geo()`  [EXTRACTED]
  scripts/process_fnlt_overspeeding_nov14.py → scripts/test_geo_nov14_full.py
- `process_day()` --calls--> `map_place_to_geo()`  [EXTRACTED]
  scripts/process_fnlt_overspeeding_nov15_16.py → scripts/test_geo_nov15_16.py
- `get_day_peaks()` --calls--> `map_btci()`  [EXTRACTED]
  scripts/verify_btci_peaks_trajectories.py → scripts/test_btci_nov14_16_sim.py

## Import Cycles
- None detected.

## Communities (157 total, 64 thin omitted)

### Community 0 - "template.sh"
Cohesion: 0.22
Nodes (18): ask(), ask_secret(), banner(), _clear(), _existing(), finish(), note(), open_url() (+10 more)

### Community 1 - "openpyxl"
Cohesion: 0.11
Nodes (16): main(), main(), parse_vectras_file(), populate_sheet(), run(), parse_vectras_file(), run(), main() (+8 more)

### Community 2 - "hitl-loop.template.sh"
Cohesion: 0.83
Nodes (3): capture(), hitl-loop.template.sh script, step()

### Community 3 - "Issue tracker: GitHub"
Cohesion: 0.06
Nodes (30): Before exploring, read these, Domain Docs, File structure, Flag ADR conflicts, Use the glossary's vocabulary, Conventions, Issue tracker: GitHub, Pull requests as a triage surface (+22 more)

### Community 7 - "Triage"
Cohesion: 0.06
Nodes (29): Bad agent brief, Behavioral, not procedural, Complete acceptance criteria, Durability over precision, Examples, Explicit scope boundaries, Good agent brief (bug), Good agent brief (enhancement) (+21 more)

### Community 8 - "📝 ARCH Document Template Guide (Beginner-Friendly)"
Cohesion: 0.06
Nodes (31): 1. Daily Accomplishment Report (End of Work Day), 2. Architecture Decision Record (ADR), 3. Feature or Project Specification, 4. Saving a New Knowledge Note or Cheat Sheet, 5. Session Closeout (Wrap Up Everything), 📝 ARCH Document Template Guide (Beginner-Friendly), Easy Copy-Paste Prompts:, ❓ Frequently Asked Questions & Troubleshooting (+23 more)

### Community 9 - "teach/SKILL.md"
Cohesion: 0.07
Nodes (25): Learning Record Format, Numbering, Optional sections, Supersession, Template, What does _not_ qualify, When to write a learning record, MISSION.md Format (+17 more)

### Community 10 - "Process"
Cohesion: 0.07
Nodes (25): 1. State the question, 2. Isolate the logic in a portable module, 3. Build the shareable HTML file, 4. Hand it over, 5. Capture the answer and the prototype, Anti-patterns, Logic Prototype, Process (+17 more)

### Community 11 - "🌧️ Complete Vault Setup & Architecture Guide"
Cohesion: 0.07
Nodes (27): 🏛️ 1. The Quadriad Architecture, 📁 2. Folder Architecture & Taxonomy, ⚙️ 3. Dotfiles & Core System Configuration, 🧩 4. Obsidian Community Plugins Suite, 🌐 5. Graphify Knowledge Graph (Connections), 🧭 6. ISM: Interpretive Structural Modeling (Direction), 🤖 7. Autonomous Skill Orchestration (11 Domains), ⚡ 8. Antigravity CLI Operational Modes & Closeout (+19 more)

### Community 12 - "Codebase Design"
Cohesion: 0.09
Nodes (21): 1. In-process, 2. Local-substitutable, 3. Remote but owned (Ports & Adapters), 4. True external (Mock), Deepening, Dependency categories, Seam discipline, Testing strategy: replace, don't layer (+13 more)

### Community 13 - "During the session"
Cohesion: 0.09
Nodes (19): ADR Format, Numbering, Optional sections, Template, What qualifies, When to offer an ADR, GLOSSARY.md Format, Rules (+11 more)

### Community 14 - "Weekly Fleet Telemetry PowerPoint Generation Workflow (Five Star & Fleets) — SOP Version 2.0"
Cohesion: 0.22
Nodes (8): 1. Core Objectives & Slide-by-Slide Deliverables for Axcel, 2. Directory & Storage Architecture, 3. Rawdata Excel Workbook Structure (Exact 13-Sheet Layout), 4. Slide Deck Architecture & Anatomy (7 Slides), 5. Step-by-Step Execution Workflow for Axcel (5 Steps), Authority Reference, Key Mandates:, Weekly Fleet Telemetry PowerPoint Generation Workflow (Five Star & Fleets) — SOP Version 3.0

### Community 15 - "HTML Report Format"
Cohesion: 0.10
Nodes (18): Call-graph collapse, Candidate card, Cross-section (good for layered shallowness), Diagram patterns, Hand-built boxes-and-arrows (when Mermaid's layout fights you), Header, HTML Report Format, Mass diagram (good for "interface as wide as implementation") (+10 more)

### Community 16 - "Ask Matt"
Cohesion: 0.12
Nodes (14): Phase boundaries, Primary and secondary sources, The five options, The tree, These are judgement calls, Ask Matt, Codebase health, Context hygiene (+6 more)

### Community 17 - "GPS Out of Route (OFR) Daily Processing Workflow - Five Star (FS)"
Cohesion: 0.12
Nodes (16): 1. File Locations & Structure (Five Star Dedicated), 2. Axcel Instruction & Calibration Protocol, 3. Worksheets & Column Layout Specifications, 4. Extraction & Transformation Rules, 5. Mandatory Sorting & Final Calibration, 6. Daily Operational Checklist for Axcel (Five Star Dedicated), A. Vectras (`OFR - [Date] Vec.xls` &rarr; `[Month] Vec Summ`), Authority Reference (+8 more)

### Community 18 - "Diagnosing Bugs"
Cohesion: 0.13
Nodes (14): Completion criterion: a tight loop that goes red, Diagnosing Bugs, Minimise, Non-deterministic bugs, Phase 1: Build a feedback loop, Phase 2: Reproduce + minimise, Phase 3: Hypothesise, Phase 4: Instrument (+6 more)

### Community 19 - "Steps"
Cohesion: 0.15
Nodes (12): 1. Detect package manager, 2. Install dependencies, 3. Initialize Husky, 4. Create `.husky/pre-commit`, 5. Create `.lintstagedrc`, 6. Create `.prettierrc` (if missing), 7. Verify, 8. Commit (+4 more)

### Community 20 - "Test-Driven Development"
Cohesion: 0.15
Nodes (10): Designing for Mockability, When to Mock, Anti-patterns, Rules of the loop, Seams: where tests go, Test-Driven Development, What a good test is, Bad Tests (+2 more)

### Community 21 - "Process"
Cohesion: 0.15
Nodes (12): 1. Gather context, 2. Explore the codebase (optional), 3. Draft vertical slices, 4. Quiz the user, 5. Publish the tickets to the configured tracker, Acceptance criteria, Blocked by, <NN>: <Ticket title> (+4 more)

### Community 22 - "writing-for-agents/SKILL.md"
Cohesion: 0.15
Nodes (11): Context pointers, Information hierarchy, Leading words, Invocation, Router skills, Skill mechanics, Splitting by invocation, Pruning (+3 more)

### Community 23 - "Steps"
Cohesion: 0.17
Nodes (11): 1. Detect the environment, 2. Install dependency-cruiser, 3. Write the config, 4. Wire it into the checks, 5. Scaffold the example package, 6. Prove the rules bite, 7. Document the convention, Notes (+3 more)

### Community 24 - "wayfinder/SKILL.md"
Cohesion: 0.17
Nodes (11): Chart the map, Fog of war, Invocation, Out of scope, Plan, don't do, Refer by name, The Map, The map body (+3 more)

### Community 25 - "Migrate to Shoehorn"
Cohesion: 0.20
Nodes (9): `as Type` → `fromPartial()`, `as unknown as Type` → `fromAny()`, Install, Large objects with few needed properties, Migrate to Shoehorn, Migration patterns, When to use each, Why shoehorn? (+1 more)

### Community 26 - "ARCH — AI Context Router"
Cohesion: 0.20
Nodes (10): 1. Purpose of ARCH, 2.1 Knowledge & Navigation Triad (Graphify Initialization), 2. Separation of Architectural Responsibilities, 3. Context Priority, 4. Active Projects, 5. Retrieval Sequence for Requests, 6. Operating Workflows, 7. Draft and Execute Modes (+2 more)

### Community 27 - "ARCH — AI Context Router"
Cohesion: 0.20
Nodes (10): 1. Purpose of ARCH, 2.1 Knowledge & Navigation Triad (Graphify Initialization), 2. Separation of Architectural Responsibilities, 3. Context Priority, 4. Active Projects, 5. Retrieval Sequence for Requests, 6. Operating Workflows, 7. Draft and Execute Modes (+2 more)

### Community 28 - "Daily Accomplishment Report - 2026-11-05"
Cohesion: 0.22
Nodes (8): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered, 5. Pending Tasks / Next Steps, 6. References & Evidence, Daily Accomplishment Report - 2026-11-05, End-of-Day Summary

### Community 29 - "Daily Accomplishment Report - 2026-11-06"
Cohesion: 0.22
Nodes (8): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered, 5. Pending Tasks / Next Steps, 6. References & Evidence, Daily Accomplishment Report - 2026-11-06, End-of-Day Summary

### Community 31 - "Daily Accomplishment Report — <% tp.date.now("YYYY-MM-DD") %>"
Cohesion: 0.22
Nodes (8): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered, 5. Pending Tasks / Next Steps, 6. References & Evidence, Daily Accomplishment Report — <% tp.date.now("YYYY-MM-DD") %>, End-of-Day Summary

### Community 32 - "Workflow: Daily Accomplishment Reports (DAR)"
Cohesion: 0.22
Nodes (9): 1. Purpose & Core Principles, 2. Note Naming & Location Conventions, 3. Daily Workflow (Step-by-Step), 4. Information Separation Matrix, 5. AI Retrieval & Query Guidelines, 6. Privacy & Security Safeguards, A. Query Mapping, B. Agent Verification & Reporting Rules (+1 more)

### Community 33 - "Steps"
Cohesion: 0.22
Nodes (8): 1. Ask scope, 2. Copy the hook script, 3. Add hook to settings, 4. Ask about customization, 5. Verify, Setup Git Guardrails, Steps, What Gets Blocked

### Community 34 - "Scaffold Exercises"
Cohesion: 0.22
Nodes (8): Directory naming, Example: stubbing from a plan, Exercise variants, Lint rules summary, Moving/renaming exercises, Required files, Scaffold Exercises, Workflow

### Community 35 - "to-spec/SKILL.md"
Cohesion: 0.22
Nodes (8): Further Notes, Implementation Decisions, Out of Scope, Problem Statement, Process, Solution, Testing Decisions, User Stories

### Community 36 - "process_ofr.py"
Cohesion: 0.32
Nodes (3): is_cagayan_exempted(), parse_cartrack_daily(), parse_vectras_daily()

### Community 37 - "Daily Accomplishment Report"
Cohesion: 0.25
Nodes (7): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Pending Tasks / Next Steps, 5. References & Evidence, Daily Accomplishment Report, End-of-Day Summary

### Community 38 - "Daily Accomplishment Report - 2026-11-09"
Cohesion: 0.25
Nodes (7): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, Daily Accomplishment Report - 2026-11-09, End-of-Day Summary

### Community 39 - "ARCH-INITIALIZATION-PROMPT.md"
Cohesion: 0.12
Nodes (14): Connecting New Files to the Central Graph, Obsidian Linking Preferences, 1. Communication Style, 1. Machine Environment, 2. Development Discipline, 2. Tooling & Applications, Connecting New Files to the Central Graph, Graphify ephemeral AST cache (preserves reports and visualizations) (+6 more)

### Community 40 - "User & Coding Preferences"
Cohesion: 0.22
Nodes (8): 1. Communication Style, 2. Development Discipline, 3. GPS Operations & Requisition Documents, 4. Excel & File Handling Discipline, 5. CISCO Overspeeding Automation Preference, 6. Out-of-Route (OFR) Scope & Fleet Isolation, 7. Universal Auto-Execution for Routine Daily Tasks, User & Coding Preferences

### Community 41 - "Workflow: AI Development & Mode Discipline"
Cohesion: 0.25
Nodes (8): 1. Repository as the Source of Truth, 2. The Development Loop, 3. Draft and Execute Operating Modes, 4. Author Approval Protocol, 5. Development Discipline Checklist, A. Draft Mode (`/draft`), B. Execute Mode (`/execute`), Workflow: AI Development & Mode Discipline

### Community 42 - "Process"
Cohesion: 0.25
Nodes (7): 1. Pin the fixed point, 2. Identify the spec source, 3. Identify the standards sources, 4. Spawn both sub-agents in parallel, 5. Aggregate, Process, Why two axes

### Community 43 - "<Questionnaire title>"
Cohesion: 0.25
Nodes (7): Anything else?, Context, Document structure, How to answer, <Questionnaire title>, <Theme heading>, What load is the system expected to handle at launch?

### Community 44 - "writing-shape/SKILL.md"
Cohesion: 0.25
Nodes (7): Conversational feel, Format arguments to actually have, Grounding, Out of scope, Pulling from the pile, The loop, Writing rhythm

### Community 45 - "Daily Accomplishment Report"
Cohesion: 0.25
Nodes (8): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered, 5. Pending Tasks / Next Steps, 6. References & Evidence, Daily Accomplishment Report, End-of-Day Summary

### Community 46 - "Workflow: AI Development & Mode Discipline"
Cohesion: 0.25
Nodes (8): 1. Repository as the Source of Truth, 2. The Development Loop, 3. Draft and Execute Operating Modes, 4. Author Approval Protocol, 5. Development Discipline Checklist, A. Draft Mode (`/draft`), B. Execute Mode (`/execute`), Workflow: AI Development & Mode Discipline

### Community 47 - "ARCH AI Context System Rules"
Cohesion: 0.25
Nodes (7): 1. Core Operating Principles, 2. Draft and Execute Modes, 3. Workflows Reference, 4. Session Closeout Procedure, 5. Excel & File Handling Discipline, 6. Skill Orchestration & Ponytail Guidelines, ARCH AI Context System Rules

### Community 48 - "Incident Log: <% tp.file.title %>"
Cohesion: 0.29
Nodes (6): 1. Problem Description & Symptoms, 2. Root Cause Analysis, 3. Step-by-Step Troubleshooting Performed, 4. Resolution & Verification, 5. Preventative Measures & Standard Operating Procedure, Incident Log: <% tp.file.title %>

### Community 49 - "<% tp.file.title %>"
Cohesion: 0.29
Nodes (6): 1. Summary, 2. Core Mechanics & Syntax, 3. Practical Code / CLI Snippet, 4. Common Gotchas & Pitfalls, 5. References & Cross-Links, <% tp.file.title %>

### Community 50 - "Feature Spec: <% tp.file.title %>"
Cohesion: 0.29
Nodes (6): 1. Overview & Goals, 2. User Stories & Acceptance Criteria, 3. Architecture & Data Flow, 4. Implementation Steps, 5. Verification & Testing Plan, Feature Spec: <% tp.file.title %>

### Community 51 - "Workflow: Session Closeout"
Cohesion: 0.29
Nodes (7): 1. Closeout Trigger, 2. Closeout Procedure: Two-Phase Synthesis, 3. Daily Note Deduplication Rules, 4. Preservation Anti-Patterns (What to Avoid), Phase 1: Synthesize & Present for Review, Phase 2: Execute Approved Persistence, Workflow: Session Closeout

### Community 52 - "Process"
Cohesion: 0.29
Nodes (6): 1. Scope the procedure, 2. Map each stage's journey, 3. Author the wizard, 4. Verify and hand off, Process, Wizard

### Community 53 - "process_ofr_nov13_15_fs.py"
Cohesion: 0.50
Nodes (4): execute_pipeline(), is_exempted_five_star_ofr(), parse_cartrack_nov13_15(), parse_vectras_nov13_14()

### Community 54 - "ADR: <% tp.file.title %>"
Cohesion: 0.33
Nodes (6): 1. Context & Problem Statement, 2. Decision Outcome, 3. Options Considered, 4. Consequences & Trade-offs, 5. Related Links, ADR: <% tp.file.title %>

### Community 55 - "Workflow: Knowledge Capture & Synthesis"
Cohesion: 0.33
Nodes (6): 1. Capture Outcomes, Not Transcripts, 2. Target Destinations in ARCH, 3. Formatting & Linking Standards, What NOT to Capture:, What to Capture:, Workflow: Knowledge Capture & Synthesis

### Community 56 - "Sections"
Cohesion: 0.33
Nodes (5): Evidence, Guidance, Merge Danger, Sections, Summary

### Community 57 - "writing-beats/SKILL.md"
Cohesion: 0.33
Nodes (5): Ending the journey, Grounding, Pulling from the pile, What is a beat, Writing rhythm

### Community 58 - "Workflow: Knowledge Capture & Synthesis"
Cohesion: 0.33
Nodes (6): 1. Capture Outcomes, Not Transcripts, 2. Target Destinations in ARCH, 3. Formatting & Linking Standards, What NOT to Capture:, What to Capture:, Workflow: Knowledge Capture & Synthesis

### Community 59 - "ARCH AI Context System Rules"
Cohesion: 0.33
Nodes (6): 1. Core Operating Principles, 2. Draft and Execute Modes, 3. Workflows Reference, 4. Session Closeout Procedure, 5. Skill Orchestration & Ponytail Guidelines, ARCH AI Context System Rules

### Community 60 - "Workflow: AI Context Retrieval"
Cohesion: 0.40
Nodes (5): 1. Natural Conversation Principles, 2. Request Classification & Routing, 3. The 8-Step Retrieval Sequence, 4. Handling Missing or Conflicting Context, Workflow: AI Context Retrieval

### Community 61 - "loop-me/SKILL.md"
Cohesion: 0.40
Nodes (4): Definition of done, The loop lens, The workspace, Vocabulary

### Community 62 - "Reference"
Cohesion: 0.40
Nodes (4): Files, Implementation vs Review, Reference, Steps

### Community 63 - "Workflow: AI Context Retrieval"
Cohesion: 0.40
Nodes (5): 1. Natural Conversation Principles, 2. Request Classification & Routing, 3. The 8-Step Retrieval Sequence, 4. Handling Missing or Conflicting Context, Workflow: AI Context Retrieval

### Community 64 - "ARCH Vault Initialization Prompt"
Cohesion: 0.40
Nodes (5): ARCH Vault Initialization Prompt, Linux / macOS (Bash / Zsh), 🤖 Master AI Agent Prompt, ⚡ Quick Option: Terminal Scaffolding First, Windows (PowerShell)

### Community 65 - "HOST-ENVIRONMENT.md"
Cohesion: 0.50
Nodes (3): 1. Machine Environment, 2. Tooling & Applications, Host Environment Configuration

### Community 66 - "chief-of-staff/SKILL.md"
Cohesion: 0.50
Nodes (3): Schedules, Strategic View, Subagents

### Community 67 - "GLOSSARY.md Format"
Cohesion: 0.50
Nodes (3): GLOSSARY.md Format, Rules, Structure

### Community 68 - "writing-fragments/SKILL.md"
Cohesion: 0.50
Nodes (3): File format, What is a fragment, Writing rhythm

### Community 69 - "ARCH — Home Dashboard"
Cohesion: 0.50
Nodes (4): ⚡ Active Focus & Quick Access, 🤖 AI Context System, ARCH — Home Dashboard, 🧭 Vault Navigation

### Community 70 - "CISCO Overspeeding Daily Auditing & Processing Workflow"
Cohesion: 0.12
Nodes (16): 1. Directory Structure & Dynamic 7-Day File Selection, 2. Standard 12-Column Excel Structure (Columns A to L), 3. Five-Phase End-to-End Execution Pipeline, 4. Worked Example Matrix (Sorted by Route A–Z &rarr; Bus No. &rarr; Time), 5. Workspace & Excel Safety Discipline, Authority Reference, CISCO Overspeeding Daily Auditing & Processing Workflow, [Evaluation A] Expressway Category (`Col L` = `'Expressway'`) (+8 more)

### Community 71 - "json"
Cohesion: 0.09
Nodes (5): main(), scrape_shopee_product(), send_telegram(), search_keys(), baseN()

### Community 72 - "CISCO Out of Route (OFR) Daily Processing Workflow (Vectras Only)"
Cohesion: 0.18
Nodes (10): 1. File Locations & Structure (CISCO Dedicated), 2. Axcel Instruction & Calibration Protocol, 3. Worksheets & Column Layout (9 Columns A to I), 4. Extraction & Transformation Steps (Vectras Only), 5. Mandatory Sorting & Final Calibration, 6. Daily Operational Checklist for Axcel (CISCO Workflow), Authority Reference, CISCO Out of Route (OFR) Daily Processing Workflow (Vectras Only) (+2 more)

### Community 109 - "Daily Accomplishment Report - 2026-11-10"
Cohesion: 0.29
Nodes (6): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, Daily Accomplishment Report - 2026-11-10

### Community 110 - "re"
Cohesion: 0.12
Nodes (6): analyze_peaks_for_date(), run(), map_btci(), run_day_sim(), map_place_to_geo(), get_day_peaks()

### Community 111 - "os"
Cohesion: 0.17
Nodes (6): run(), map_place_to_geo(), run(), process_day(), run(), map_place_to_geo()

### Community 112 - "xml_etree_elementtree"
Cohesion: 0.23
Nodes (6): create_tx_body(), update_presentation(), verify_updated_pptx(), create_tx_body(), update_presentation(), verify_updated_pptx()

### Community 113 - "openpyxl"
Cohesion: 0.13
Nodes (8): analyze(), parse_vectras_file(), parse_vectras_file(), populate_sheet(), run(), verify_workbook(), verify(), verify()

### Community 114 - "Daily Accomplishment Report - 2026-11-12"
Cohesion: 0.29
Nodes (6): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, Daily Accomplishment Report - 2026-11-12

### Community 116 - "clean_ofr_report.py"
Cohesion: 0.27
Nodes (6): newest_report_file(), process_latest_ofr(), read_processed_log(), split_datetime(), split_object(), write_processed_log()

### Community 117 - "Daily Accomplishment Report - 2026-11-13"
Cohesion: 0.29
Nodes (6): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, Daily Accomplishment Report - 2026-11-13

### Community 118 - "Daily Accomplishment Report - 2026-11-16"
Cohesion: 0.18
Nodes (10): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, A. Five Star (FS) Out-of-Route (OFR) Processing (Nov 13–15 Car & Nov 13–15 Vec), B. CISCO Out-of-Route (OFR) Processing (Nov 12–15), C. CISCO Overspeeding Nov 13 Processing (Latest SOP Compliance) (+2 more)

### Community 119 - "FNLT & BTCI Overspeeding Daily Auditing, Peak Speed & NB/SB Direction Workflow"
Cohesion: 0.12
Nodes (15): 1. Directory Structure & 7-Day Master Workbook Selection, 2. Five Critical Rules & Key Differences from Standard CISCO SOP, 3. Updated Master 13-Column Excel Structure (Columns A – M), 4. End-to-End Operational Pipeline (Phases 1 to 4), 5. Detailed Step-by-Step Execution Guide, 6. Worked Example Decision Matrix, A. FNLT Directories, Authority References (+7 more)

### Community 120 - "process_ofr_nov10_fs.py"
Cohesion: 0.60
Nodes (4): execute(), inspect_and_simulate(), parse_cartrack_nov10(), parse_vectras_nov10()

### Community 121 - "xlrd"
Cohesion: 0.18
Nodes (9): execute_pipeline(), parse_cartrack_raw(), parse_vectras_raw(), parse_cartrack_nov06_08(), run(), execute(), inspect_and_simulate(), parse_cartrack_nov09() (+1 more)

### Community 122 - "process_ofr_nov11_fs.py"
Cohesion: 0.60
Nodes (4): execute(), inspect_and_simulate(), parse_cartrack_nov11(), parse_vectras_nov11()

### Community 123 - "process_btci_overspeeding_nov14_16.py"
Cohesion: 0.43
Nodes (3): main(), map_btci(), process_day()

### Community 124 - "Daily Accomplishment Report - 2026-11-17"
Cohesion: 0.29
Nodes (6): 1. Accomplishments, 2. Tasks Performed, 3. Technical Knowledge & Insights, 4. Issues Encountered & Resolutions, 5. References & Evidence, Daily Accomplishment Report - 2026-11-17

### Community 125 - "process_ofr_nov15_vec_fs.py"
Cohesion: 0.47
Nodes (3): execute_pipeline(), is_exempted_five_star_ofr(), parse_vectras_nov15()

### Community 126 - "Workflow: Daily Accomplishment Reports (DAR)"
Cohesion: 0.22
Nodes (9): 1. Purpose & Core Principles, 2. Note Naming & Location Conventions, 3. Daily Workflow (Step-by-Step), 4. Information Separation Matrix, 5. AI Retrieval & Query Guidelines, 6. Privacy & Security Safeguards, A. Query Mapping, B. Agent Verification & Reporting Rules (+1 more)

### Community 127 - "Workflow: Session Closeout"
Cohesion: 0.29
Nodes (7): 1. Closeout Trigger, 2. Closeout Procedure: Two-Phase Synthesis, 3. Daily Note Deduplication Rules, 4. Preservation Anti-Patterns (What to Avoid), Phase 1: Synthesize & Present for Review, Phase 2: Execute Approved Persistence, Workflow: Session Closeout

### Community 129 - "process_ofr_nov12_fs.py"
Cohesion: 0.60
Nodes (4): execute(), inspect_and_simulate(), parse_cartrack_nov12(), parse_vectras_nov12()

### Community 130 - "process_ofr_nov16_fs.py"
Cohesion: 0.48
Nodes (4): execute_pipeline(), is_exempted_five_star_ofr(), parse_cartrack_nov16(), parse_vectras_nov16()

### Community 131 - "Shopee 24/7 Price Tracker 🚀"
Cohesion: 0.50
Nodes (3): How It Works, Monitored Product, Shopee 24/7 Price Tracker 🚀

### Community 132 - "ARCH — Home Dashboard"
Cohesion: 0.50
Nodes (4): ⚡ Active Focus & Quick Access, 🤖 AI Context System, ARCH — Home Dashboard, 🧭 Vault Navigation

### Community 133 - "Global System & Coding Preferences"
Cohesion: 0.50
Nodes (4): AI Instructions, Coding Standards, Global System & Coding Preferences, System Behaviors

### Community 134 - "Global System & Coding Preferences"
Cohesion: 0.50
Nodes (4): AI Instructions, Coding Standards, Global System & Coding Preferences, System Behaviors

## Knowledge Gaps
- **64 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Should `openpyxl` be split into smaller, more focused modules?**
  _Cohesion score 0.10756302521008404 - nodes in this community are weakly interconnected._
- **Should `Issue tracker: GitHub` be split into smaller, more focused modules?**
  _Cohesion score 0.05555555555555555 - nodes in this community are weakly interconnected._
- **Should `Triage` be split into smaller, more focused modules?**
  _Cohesion score 0.0625 - nodes in this community are weakly interconnected._
- **Should `📝 ARCH Document Template Guide (Beginner-Friendly)` be split into smaller, more focused modules?**
  _Cohesion score 0.0625 - nodes in this community are weakly interconnected._
- **Should `teach/SKILL.md` be split into smaller, more focused modules?**
  _Cohesion score 0.06896551724137931 - nodes in this community are weakly interconnected._
- **Should `Process` be split into smaller, more focused modules?**
  _Cohesion score 0.07407407407407407 - nodes in this community are weakly interconnected._
- **Should `🌧️ Complete Vault Setup & Architecture Guide` be split into smaller, more focused modules?**
  _Cohesion score 0.07142857142857142 - nodes in this community are weakly interconnected._