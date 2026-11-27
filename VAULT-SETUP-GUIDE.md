# 🌧️ Complete Vault Setup & Architecture Guide

This document is the **definitive, end-to-end blueprint** for setting up, configuring, and operating the **Rain Vault**. It details every component from the core quadriad architecture and folder taxonomy to autonomous skill orchestration, plugin provisioning, Graphify topology, and automated bootstrap scripts.

---

## 📑 Table of Contents
1. [🏛️ The Quadriad Architecture](#️-1-the-quadriad-architecture)
2. [📁 Folder Architecture & Taxonomy](#-2-folder-architecture--taxonomy)
3. [⚙️ Dotfiles & Core System Configuration](#️-3-dotfiles--core-system-configuration)
4. [🧩 Obsidian Community Plugins Suite](#-4-obsidian-community-plugins-suite)
5. [🌐 Graphify Knowledge Graph (Connections)](#-5-graphify-knowledge-graph-connections)
6. [🧭 ISM: Interpretive Structural Modeling (Direction)](#-6-ism-interpretive-structural-modeling-direction)
7. [🤖 Autonomous Skill Orchestration (11 Domains)](#-7-autonomous-skill-orchestration-11-domains)
8. [⚡ Antigravity CLI Operational Modes & Closeout](#-8-antigravity-cli-operational-modes--closeout)
9. [🚀 One-Click Automated Bootstrap Script](#-9-one-click-automated-bootstrap-script)

---

## 🏛️ 1. The Quadriad Architecture

The vault is engineered as a cybernetic knowledge and engineering workspace governed by four interdependent pillars:

$$\mathbf{Antigravity}\;(\text{Executor}) + \mathbf{Obsidian}\;(\text{Memory}) + \mathbf{Graphify}\;(\text{Connections}) + \mathbf{ISM}\;(\text{Direction})$$

### Pillar Definitions
| Pillar | Archetype | Component | Role & Responsibilities |
|---|---|---|---|
| **⚡ Executor** | **Runtime** | **Antigravity CLI** | Autonomous task execution, tool use, terminal interaction, surgical development (Ponytail discipline), `/draft` vs `/execute` modes, and verification. |
| **🧠 Memory** | **Storage** | **Obsidian** | Persistent long-term storage, atomic markdown notes, Daily Accomplishment Reports (DAR), Architecture Decision Records (ADR), human UI. |
| **🌐 Connections** | **Topology** | **Graphify** | Multi-dimensional relationship graph, AST entity extraction, semantic clustering, shortest-path calculation, and scoped subgraphs. |
| **🧭 Direction** | **Governance** | **ISM** | Interpretive Structural Modeling, execution precedence ($A \prec B$), reachability matrices, stage gates, and decision hierarchies. |

### The Cybernetic Feedback Loop

```mermaid
flowchart TD
    Direction["🧭 ISM (Direction)<br>• Precedence Ordering (A ≺ B)<br>• Reachability Matrices<br>• Stage Gates (/draft ➔ /execute)"]
    Executor["⚡ Antigravity (Executor)<br>• Surgical Implementation<br>• Automated Testing & Lints<br>• Session Synthesis"]
    Memory["🧠 Obsidian (Memory)<br>• 01-Projects: Active Specs<br>• 02-Journal: Daily Logs (DAR)<br>• 04-System: ADRs & Rules"]
    Connections["🌐 Graphify (Connections)<br>• AST Entity Extraction<br>• Community Clusters<br>• Scoped Subgraph Queries"]

    Direction -->|"Dictates execution sequence"| Executor
    Executor -->|"Logs verified outcomes"| Memory
    Memory -->|"Provides raw notes & wikilinks"| Connections
    Connections -->|"Supplies relational topology"| Direction
    Connections -.->|"Fast targeted lookups (graphify query/path)"| Executor
```

---

## 📁 2. Folder Architecture & Taxonomy

The vault adopts a standardized numeric prefix hierarchy that guarantees consistent sorting in Obsidian and terminal interfaces:

```text
Rain Vault/
├── 00-Inbox/                                      # Rapid note capture and raw intake (.gitkeep)
├── 01-Projects/                                   # Active project hubs, specifications, tracking (.gitkeep)
├── 02-Journal/
│   ├── Daily/
│   │   └── Daily-Accomplishment-Report-Template.md # DAR template for daily rollups
│   └── Logs/                                      # Diagnostic terminal dumps and logs (.gitkeep)
├── 03-Knowledge/                                  # Categorized domain reference & guides
│   ├── AI/                                        # Prompt patterns, LLM architectures, agents
│   ├── General/                                   # Cross-cutting methodologies & mental models
│   ├── Linux/                                     # Shell scripts, systemd, kernel configs
│   ├── Programming/                               # Language idioms, data structures, patterns
│   └── Windows/                                   # PowerShell, registry, OS administration
├── 04-System/                                     # System configurations & AI routing
│   ├── Decisions/                                 # Architectural Decision Records (ADRs) (.gitkeep)
│   ├── Environment/
│   │   └── HOST-ENVIRONMENT.md                   # Machine specs, paths, tool versions
│   ├── ISM/                                       # Interpretive Structural Modeling maps
│   │   ├── DECISION-HIERARCHY.md                  # Constraint propagation models
│   │   ├── ISM-SYSTEM-MAP.md                      # Warfield 4-level structural model
│   │   └── WORKFLOW-PRECEDENCE-MAP.md             # Precedence digraphs & stage gates
│   ├── Preferences/
│   │   ├── OBSIDIAN-LINKING-PREFERENCE.md         # Graph-linking and naming rules
│   │   └── USER-PREFERENCES.md                    # Coding & communication standards
│   ├── Workflows/                                 # Standard operating procedures
│   │   ├── AI-CONTEXT-RETRIEVAL.md
│   │   ├── AI-DEVELOPMENT-WORKFLOW.md
│   │   ├── DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW.md
│   │   ├── KNOWLEDGE-CAPTURE-WORKFLOW.md
│   │   └── SESSION-CLOSEOUT-WORKFLOW.md
│   ├── AI-CONTEXT.md                              # Primary context router for AI assistants
│   ├── ARCHITECTURE.md                            # Canonical Quadriad Architecture blueprint
│   ├── GRAPHIFY.md                                # Graphify CLI operations & maintenance guide
│   ├── PLUGINS.md                                 # Installed plugins catalog & hotkey guide
│   ├── Preferences.md                             # Global preferences hub
│   └── SKILL-ORCHESTRATION.md                     # 11-Domain Skill Activation Matrix
├── 99-Archive/                                    # Paused, completed, or legacy projects (.gitkeep)
├── Attachments/                                   # Default store for images, audio, pasted files
├── graphify-out/                                  # Knowledge graph output (graph.json, graph.html)
├── .agents/                                       # Antigravity global agent config (symlinked from home)
│   ├── rules/                                     # Always-on agent rules (graphify.md, skill-orchestration.md)
│   ├── skills/                                    # 50+ installed agent skill packs
│   └── workflows/                                 # Agent workflow definitions
├── .gitignore                                     # Excludes caches, temporary logs, system files
├── GEMINI.md                                      # Workspace instruction file & safety rules
├── HOME.md                                        # Central dashboard navigation portal
├── VAULT-SETUP-GUIDE.md                           # This setup guide
└── Welcome.md                                     # Starter note with quick actions
```

---

## ⚙️ 3. Dotfiles & Core System Configuration

### A. Windows Explorer Visibility
To make all dotfiles and folders visible in Windows File Explorer:
```powershell
Set-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'Hidden' -Value 1
Set-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'HideFileExt' -Value 0
Get-Process explorer -ErrorAction SilentlyContinue | Stop-Process -Force
```

### B. `.agents` Folder — Inside the Vault with a Home Junction

The `.agents` folder (Antigravity global config) lives **inside the vault** at `Rain Vault\.agents\` so it is visible and editable in Obsidian. A Windows junction at the home directory ensures the Antigravity CLI still finds it at its default discovery path.

**One-time setup:**
```powershell
# 1. Move .agents into the vault (if it exists at home)
if (Test-Path "C:\Users\$env:USERNAME\.agents") {
    Move-Item "C:\Users\$env:USERNAME\.agents" "C:\Users\$env:USERNAME\Documents\Rain Vault\.agents"
}

# 2. Create a junction at the old location pointing back into the vault
New-Item -ItemType Junction `
    -Path "C:\Users\$env:USERNAME\.agents" `
    -Target "C:\Users\$env:USERNAME\Documents\Rain Vault\.agents"
```

> [!IMPORTANT]
> Never use `Copy-Item` here — only a **junction** keeps both paths in sync. The vault IS the source of truth; the home path is just an alias for the CLI.

**Resulting layout:**
```
C:\Users\OJT\.agents  ──(junction)──►  Rain Vault\.agents\
                                            ├── rules\
                                            │   ├── graphify.md
                                            │   └── skill-orchestration.md
                                            ├── skills\       (50+ skill packs)
                                            └── workflows\
```

### C. Core Obsidian Settings (`.obsidian/app.json`)
```json
{"legacyEditor":false,"livePreview":true,"attachmentFolderPath":"Attachments","showUnsupportedFiles":true}
```

> [!WARNING]
> **Always write Obsidian JSON files without UTF-8 BOM.** PowerShell 5.1's default `-Encoding utf8` writes a BOM (`0xEF 0xBB 0xBF`) that silently breaks Obsidian's JSON parser — plugins will show "0 installed" and settings won't load. Always use:
> ```powershell
> $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
> [System.IO.File]::WriteAllText($path, $content, $utf8NoBom)
> ```

### D. Daily Notes & Templates Automations
1. **`.obsidian/daily-notes.json`**:
```json
{"format":"YYYY-MM-DD","folder":"02-Journal/Daily","template":"02-Journal/Daily/Daily-Accomplishment-Report-Template"}
```
2. **`.obsidian/templates.json`**:
```json
{"folder":"02-Journal/Daily"}
```

### E. Vault `.gitignore`
```gitignore
# Obsidian ephemeral UI & layout cache
.obsidian/workspace.json
.obsidian/workspace-mobile.json
.obsidian/graph.json
.obsidian/cache/
.obsidian/plugins/*/data.json.bak

# OS generated files
.DS_Store
Thumbs.db

# Graphify ephemeral AST cache (preserves reports and visualizations)
graphify-out/cache/

# Local AI assistant scratchpads & temporary logs
*.tmp
*.log
```

### F. Enabling Dotfile Visibility in Obsidian Sidebar

After installing all plugins, **manually enable** the two Show Hidden Files plugins in Obsidian:

1. Open **Settings → Community Plugins**
2. Scroll to `Show Hidden Files` → toggle **ON**
3. Scroll to `Show All Hidden Files` → toggle **ON**
4. Restart Obsidian (`Ctrl+R` or close & reopen)

The sidebar will then show `.obsidian/`, `.agents/`, `.gitignore`, and all other dotfiles.

> [!TIP]
> **If plugins show "0 installed" after setup:** Obsidian may have cached stale state. Clear it by closing Obsidian and deleting log files from `%APPDATA%\obsidian\Local Storage\leveldb\*.log`, then reopen. This forces Obsidian to re-scan plugin manifests from disk.
>
> ```powershell
> Get-Process Obsidian -ErrorAction SilentlyContinue | Stop-Process -Force
> Remove-Item "$env:APPDATA\obsidian\Local Storage\leveldb\*.log" -Force
> Start-Process "$env:LOCALAPPDATA\Programs\Obsidian\Obsidian.exe"
> ```

---

## 🧩 4. Obsidian Community Plugins Suite

The vault is equipped with 12 community plugins to support rapid editing, project management, and total file transparency:

| Plugin | ID | Purpose | Configuration |
|---|---|---|---|
| **Dataview** | `dataview` | SQL-like metadata queries for DAR rollups, tasks, and project indexes. | `DataviewJS` & inline queries enabled. |
| **Omnisearch** | `omnisearch` | Instant AI/fuzzy text search across notes, PDFs, and code. | Default indexing enabled. |
| **Advanced Tables** | `table-editor-obsidian` | Auto-formatting markdown tables, spreadsheet navigation (Tab/Enter). | Auto-formatting on. |
| **Calendar** | `calendar-beta` | Sidebar mini-calendar linking to `02-Journal/Daily/YYYY-MM-DD.md`. | Integrated with Daily Notes plugin. |
| **Kanban** | `obsidian-kanban` | Markdown-backed Kanban boards for tracking tasks in `01-Projects/`. | Standard Kanban renderer. |
| **QuickAdd** | `quickadd` | Hotkey-driven rapid capture into `00-Inbox/` or today's journal. | Custom capture macros. |
| **Excalidraw** | `obsidian-excalidraw-plugin` | Vector whiteboard for drawing architecture models and ISM digraphs. | Auto-load enabled. |
| **Templater** | `templater-obsidian` | Dynamic JavaScript templating with date math and prompt variables. | Template folder configured. |
| **Linter** | `obsidian-linter` | Auto-formats Markdown syntax, frontmatter keys, and whitespace. | Lint-on-save enabled. |
| **Obsidian Git** | `obsidian-git` | Version control, automatic commit intervals, and remote push/pull. | Configured for git backups. |
| **Show Hidden Files** | `show-hidden-files` | Reveals dotfiles (`.gitignore`, `.gitkeep`, `.env`) in Obsidian file explorer. | `showHiddenFiles: true`. |
| **Show All Hidden Files** | `show-all-hidden-files` | Unmasks internal directories (including `.obsidian`) in the file tree. | `ignoredNames: []`. |

All enabled plugins are listed in [community-plugins.json](file:///C:/Users/OJT/Documents/Rain%20Vault/.obsidian/community-plugins.json).

---

## 🌐 5. Graphify Knowledge Graph (Connections)

Graphify provides automated AST-level code and documentation parsing, community clustering, and graph querying.

### Installation
```bash
pip install graphifyy
```

### Core Operations
1. **Incremental AST Refresh (Zero API Cost)**:
   ```bash
   graphify update .
   ```
   Scans all notes and code, updating `graphify-out/graph.json`, `graphify-out/graph.html`, and `graphify-out/GRAPH_REPORT.md`.
2. **Context Retrieval Queries**:
   - `graphify query "<question>"`: Returns targeted nodes and semantic clusters.
   - `graphify path "<Node A>" "<Node B>"`: Computes the shortest dependency route.
   - `graphify explain "<concept>"`: Explains a god-node and its immediate connections.
3. **Interactive Visualizer**:
   Open [graphify-out/graph.html](file:///C:/Users/OJT/Documents/Rain%20Vault/graphify-out/graph.html) in any browser to explore the 2D/3D interactive force-directed graph.

---

## 🧭 6. ISM: Interpretive Structural Modeling (Direction)

ISM transforms qualitative relationships into rigorous, stage-gated directional models.

### Warfield's 4-Level Structural Hierarchy
```mermaid
flowchart TD
    subgraph Level4["Level IV: Autonomous Execution (Antigravity)"]
        L4_1["Tool Calls & Terminal Operations"]
        L4_2["Code Modifications & Automated Tests"]
        L4_3["DAR / ADR Synthesis & Rollup"]
    end

    subgraph Level3["Level III: Direction & Governance (ISM)"]
        L3_1["Precedence Relations (A ≺ B)"]
        L3_2["Stage Gates & Mode Gating (/draft ➔ /execute)"]
        L3_3["Decision Hierarchies (ADRs ➔ Tasks)"]
    end

    subgraph Level2["Level II: Relational Topology (Graphify)"]
        L2_1["AST-Extracted Entity Graph"]
        L2_2["Community Clusters & God-Nodes"]
        L2_3["Shortest Path & Neighborhood Traversals"]
    end

    subgraph Level1["Level I: Persistent Knowledge & Memory (Obsidian)"]
        L1_1["Markdown Notes & Folders (00-Inbox ... 99-Archive)"]
        L1_2["Daily Accomplishment Reports (02-Journal)"]
        L1_3["Architectural Decision Records (04-System/Decisions)"]
        L1_4["Domain Reference & Guides (03-Knowledge)"]
    end

    Level1 -->|"Structural Nodes"| Level2
    Level2 -->|"Connected Subgraphs"| Level3
    Level3 -->|"Constrained Vectors"| Level4
    Level4 -.->|"Verified Outcomes Feedback"| Level1
```

### Core Inviolable Precedence Rules ($A \prec B$)
1. **Investigation $\prec$ Drafting**: Inspect the live codebase before proposing changes.
2. **Drafting $\prec$ Approval**: Propose diffs in `/draft` mode; do not mutate files without approval.
3. **Approval $\prec$ Execution**: User approves via `/execute` before mutating actions occur.
4. **Execution $\prec$ Verification**: Run tests, linters, and type checkers immediately after changes.
5. **Verification $\prec$ Persistence**: Only verified facts are recorded into DAR or ADR notes.

---

## 🤖 7. Autonomous Skill Orchestration (11 Domains)

Configured globally at [C:/.agents/rules/skill-orchestration.md](file:///C:/Users/OJT/.agents/rules/skill-orchestration.md) and inside the vault at [04-System/SKILL-ORCHESTRATION.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/SKILL-ORCHESTRATION.md).

### The 11-Domain Skill Matrix
| # | Domain | Core Trigger | Target Skills | Quality Gates & Conventions |
|---|---|---|---|---|
| **1** | **Second Brain & Obsidian** | Authoring notes, wikilinks, callouts, diagrams | `obsidian-markdown`, `mermaid-expert`, `obsidian-bases`, `obsidian-cli` | Use `[[wikilinks]]`, standard callouts, valid Mermaid syntax. |
| **2** | **Product Strategy & Specs** | PRD scoping, MoSCoW, gap analysis | `product-manager`, `business-analyst`, `spec-driven-development` | Every requirement gets unique IDs (`FR-XXX`, `SR-XXX`). |
| **3** | **Implementation Planning** | Non-trivial multi-step tasks | `writing-plans`, `concise-planning`, `plan-writing` | Break into atomic 2-to-5-min steps with test verification. |
| **4** | **System Architecture & DB** | C4 boundaries, ADRs, 3NF schema, Postgres | `c4-architecture`, `software-architecture`, `database-design`, `postgres-best-practices` | 4-layer architecture, versioned migrations, explicit indexes. |
| **5** | **Backend Engineering** | FastAPI, Pydantic v2, REST design | `fastapi-pro`, `fastapi-router-py`, `pydantic-models-py`, `async-python-patterns` | Non-blocking `async def`, dependency injection, standard envelopes. |
| **6** | **Frontend Engineering** | React, TypeScript, TanStack Query | `react-best-practices`, `typescript-pro`, `tanstack-query-expert`, `zustand-store-ts` | Zero `any`, custom query hooks (no `useEffect` fetching), optimistic updates. |
| **7** | **UI/UX Craft & Anti-Slop** | Micro-interactions (<100ms), design tokens | `emil-design-eng`, `anti-slop-design`, `antigravity-design-expert`, `radix-ui-design-system` | Ban AI slop tropes; 8-state buttons; 7-axis quality gate $\ge 4$. |
| **8** | **AI Multimodal & Graphs** | Vision OCR, streaming, Graphify | `gemini-api-dev`, `gemini-live-api-dev`, `graphify` | Structured JSON responses; query graph before file searches. |
| **9** | **QA & Automated Testing** | TDD, unit, integration, and E2E tests | `test-driven-development`, `pytest-skill`, `vitest-skill`, `playwright-skill` | Failing test first; isolated DB rollbacks; sub-100ms UI feedback. |
| **10** | **Security & Operations** | Zero Trust, rate limiting, Docker | `security-audit`, `api-security`, `docker-compose` | Validate all inputs with Zod/Pydantic; non-root Docker containers. |
| **11** | **Engineering Discipline** | Debugging, code review, refactoring | `systematic-debugging`, `code-review-excellence`, `code-refactoring` | **Iron Law:** No fixes without root-cause investigation first. |

---

## ⚡ 8. Antigravity CLI Operational Modes & Closeout

### A. Execution Modes
- **/draft Mode**: Non-destructive analysis, system design, proposed file diffs, and verification checklists. **Mutating filesystem calls and shell commands are strictly forbidden.**
- **/execute Mode**: Activated when the user explicitly issues `/execute`. Surgical application of approved changes followed by automated verification and honest reporting.

### B. Two-Phase Session Closeout Procedure
Initiated when the user says **"Close out this session."**:
1. **Phase 1 (Synthesize & Review Gate)**:
   - Summarize accomplishments, architectural decisions, reusable lessons, and open tasks.
   - Present proposed note targets (e.g. `02-Journal/Daily/YYYY-MM-DD.md`).
   - **Pause and wait for user approval. Do NOT write files yet.**
2. **Phase 2 (Persist Approved Updates)**:
   - Update today's Daily Note using [Daily-Accomplishment-Report-Template.md](file:///C:/Users/OJT/Documents/Rain%20Vault/02-Journal/Daily/Daily-Accomplishment-Report-Template.md).
   - Update project hubs and ADRs.
   - Execute `graphify update .` to synchronize new nodes into the topology.

---

## 🚀 9. One-Click Automated Bootstrap Script

To replicate this exact setup from scratch on any Windows machine, run this self-contained PowerShell script:

```powershell
# ==============================================================================
# RAIN VAULT: FULL AUTOMATED BOOTSTRAP SCRIPT (Windows PowerShell)
# ==============================================================================
$ErrorActionPreference = "Stop"
$VaultPath = "C:\Users\$env:USERNAME\Documents\Rain Vault"

Write-Host "🌧️ Initializing Rain Vault at: $VaultPath" -ForegroundColor Cyan

# ⚠️ CRITICAL: Use BOM-free UTF-8 for ALL Obsidian JSON files.
# PowerShell 5.1's -Encoding utf8 writes a BOM (0xEF 0xBB 0xBF) that silently
# breaks Obsidian's JSON parser — plugins show "0 installed" and settings fail.
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# 1. Scaffold Directory Taxonomy
$Dirs = @(
    "00-Inbox", "01-Projects", "02-Journal/Daily", "02-Journal/Logs",
    "03-Knowledge/AI", "03-Knowledge/General", "03-Knowledge/Linux",
    "03-Knowledge/Programming", "03-Knowledge/Windows",
    "04-System/Decisions", "04-System/Environment", "04-System/ISM",
    "04-System/Preferences", "04-System/Workflows",
    "99-Archive", "Attachments", ".obsidian/plugins"
)
foreach ($d in $Dirs) {
    New-Item -ItemType Directory -Force -Path (Join-Path $VaultPath $d) | Out-Null
}

# 2. Create Preservation .gitkeep Files
@("00-Inbox/.gitkeep", "01-Projects/.gitkeep", "02-Journal/Logs/.gitkeep",
  "04-System/Decisions/.gitkeep", "99-Archive/.gitkeep") | ForEach-Object {
    New-Item -ItemType File -Force -Path (Join-Path $VaultPath $_) | Out-Null
}

# 3. Create .gitignore (plain text, BOM-free)
$Gitignore = ".obsidian/workspace.json`n.obsidian/workspace-mobile.json`n.obsidian/graph.json`n.obsidian/cache/`n.obsidian/plugins/*/data.json.bak`n.DS_Store`nThumbs.db`ngraphify-out/cache/`n*.tmp`n*.log"
[System.IO.File]::WriteAllText((Join-Path $VaultPath ".gitignore"), $Gitignore, $utf8NoBom)

# 4. Configure .obsidian Core Settings (all BOM-free)
[System.IO.File]::WriteAllText(
    (Join-Path $VaultPath ".obsidian/app.json"),
    '{"legacyEditor":false,"livePreview":true,"attachmentFolderPath":"Attachments","showUnsupportedFiles":true}',
    $utf8NoBom
)
[System.IO.File]::WriteAllText(
    (Join-Path $VaultPath ".obsidian/daily-notes.json"),
    '{"format":"YYYY-MM-DD","folder":"02-Journal/Daily","template":"02-Journal/Daily/Daily-Accomplishment-Report-Template"}',
    $utf8NoBom
)
[System.IO.File]::WriteAllText(
    (Join-Path $VaultPath ".obsidian/templates.json"),
    '{"folder":"02-Journal/Daily"}',
    $utf8NoBom
)

# 5. Download and Install the 12 Community Plugins
$Plugins = @(
    "blacksmithgu/obsidian-dataview",
    "scambier/obsidian-omnisearch",
    "tgrosinger/advanced-tables-obsidian",
    "liamcain/obsidian-calendar-plugin",
    "mgmeyers/obsidian-kanban",
    "chhoumann/quickadd",
    "zsviczian/obsidian-excalidraw-plugin",
    "SilentVoid13/Templater",
    "platers/obsidian-linter",
    "Vinzent03/obsidian-git",
    "witi42/obsidian-show-hidden-files",
    "anatoliykmetyuk/show-all-hidden-files"
)

$InstalledIDs = @()
$PluginsDir = Join-Path $VaultPath ".obsidian/plugins"

foreach ($repo in $Plugins) {
    try {
        Write-Host "  Installing $repo..." -ForegroundColor Yellow
        $api = "https://api.github.com/repos/$repo/releases/latest"
        $rel = Invoke-RestMethod -Uri $api -Headers @{ "User-Agent" = "PowerShell" }
        $manifestAsset = $rel.assets | Where-Object { $_.name -eq "manifest.json" }
        $manifestRaw = (Invoke-WebRequest -Uri $manifestAsset.browser_download_url -Headers @{ "User-Agent" = "PowerShell" }).Content
        $manifestObj = $manifestRaw | ConvertFrom-Json
        $id = $manifestObj.id

        $pDir = Join-Path $PluginsDir $id
        New-Item -ItemType Directory -Force -Path $pDir | Out-Null
        # Write manifest.json BOM-free (use raw content, not re-serialized)
        [System.IO.File]::WriteAllText((Join-Path $pDir "manifest.json"), $manifestRaw, $utf8NoBom)

        $mainAsset = $rel.assets | Where-Object { $_.name -eq "main.js" }
        if ($mainAsset) {
            Invoke-WebRequest -Uri $mainAsset.browser_download_url -OutFile (Join-Path $pDir "main.js") -Headers @{ "User-Agent" = "PowerShell" }
        }
        $stylesAsset = $rel.assets | Where-Object { $_.name -eq "styles.css" }
        if ($stylesAsset) {
            Invoke-WebRequest -Uri $stylesAsset.browser_download_url -OutFile (Join-Path $pDir "styles.css") -Headers @{ "User-Agent" = "PowerShell" }
        }
        $InstalledIDs += $id
    } catch {
        Write-Warning "Failed $repo: $($_.Exception.Message)"
    }
}

# 6. Enable Community Plugins (BOM-free compact JSON array)
$communityJson = '[' + (($InstalledIDs | ForEach-Object { '"' + $_ + '"' }) -join ',') + ']'
[System.IO.File]::WriteAllText((Join-Path $VaultPath ".obsidian/community-plugins.json"), $communityJson, $utf8NoBom)

# 7. Move .agents inside vault + create home junction for CLI compatibility
$HomeAgents  = "C:\Users\$env:USERNAME\.agents"
$VaultAgents = Join-Path $VaultPath ".agents"
if (Test-Path $HomeAgents) {
    $isJunction = (Get-Item $HomeAgents).Attributes -band [System.IO.FileAttributes]::ReparsePoint
    if (-not $isJunction) {
        Move-Item $HomeAgents $VaultAgents -Force
        Write-Host "  Moved .agents into vault" -ForegroundColor Yellow
        New-Item -ItemType Junction -Path $HomeAgents -Target $VaultAgents | Out-Null
        Write-Host "  Junction: $HomeAgents -> $VaultAgents" -ForegroundColor Yellow
    }
} else {
    New-Item -ItemType Directory -Force -Path $VaultAgents | Out-Null
    New-Item -ItemType Junction -Path $HomeAgents -Target $VaultAgents | Out-Null
    Write-Host "  Created .agents in vault with home junction" -ForegroundColor Yellow
}

# 8. Unmask Hidden Files in Windows Explorer
Set-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'Hidden' -Value 1
Set-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'HideFileExt' -Value 0
Get-Process explorer -ErrorAction SilentlyContinue | Stop-Process -Force

# 9. Register Vault in Obsidian Configuration (BOM-free)
$ObsidianJsonPath = "$env:APPDATA\obsidian\obsidian.json"
$VaultId = [System.Guid]::NewGuid().ToString("N").Substring(0, 16)
$Ts = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
$escapedPath = $VaultPath.Replace('\', '\\')
$ObsidianConfig = "{`"vaults`":{`"$VaultId`":{`"path`":`"$escapedPath`",`"ts`":$Ts,`"open`":true}}}"
[System.IO.File]::WriteAllText($ObsidianJsonPath, $ObsidianConfig, $utf8NoBom)

# 10. Clear Obsidian LevelDB cache (forces fresh plugin manifest scan on first launch)
$leveldb = "$env:APPDATA\obsidian\Local Storage\leveldb"
if (Test-Path $leveldb) {
    Remove-Item "$leveldb\*.log" -Force -ErrorAction SilentlyContinue
    Write-Host "  LevelDB cache cleared" -ForegroundColor Yellow
}

# 11. Initialize Graphify Topology
Push-Location $VaultPath
try {
    if (Get-Command graphify -ErrorAction SilentlyContinue) {
        Write-Host "  Building Graphify Knowledge Graph..." -ForegroundColor Yellow
        graphify update .
    }
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "✅ Rain Vault provisioned successfully!" -ForegroundColor Green
Write-Host "📌 FINAL MANUAL STEP: Open Obsidian → Settings → Community Plugins" -ForegroundColor Cyan
Write-Host "   → Toggle ON: 'Show Hidden Files' and 'Show All Hidden Files'" -ForegroundColor Cyan
Write-Host "   → Press Ctrl+R — dotfiles (.agents, .obsidian, .gitignore) will appear in sidebar." -ForegroundColor Cyan
```

---

## 📌 Quick Access Links
- **Master Navigation:** [HOME.md](file:///C:/Users/OJT/Documents/Rain%20Vault/HOME.md)
- **AI Context Router:** [04-System/AI-CONTEXT.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/AI-CONTEXT.md)
- **Architecture Blueprint:** [04-System/ARCHITECTURE.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/ARCHITECTURE.md)
- **Skill Orchestration Matrix:** [04-System/SKILL-ORCHESTRATION.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/SKILL-ORCHESTRATION.md)
- **ISM Direction System:** [04-System/ISM/ISM-SYSTEM-MAP.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/ISM/ISM-SYSTEM-MAP.md)
- **Plugins Catalog:** [04-System/PLUGINS.md](file:///C:/Users/OJT/Documents/Rain%20Vault/04-System/PLUGINS.md)
