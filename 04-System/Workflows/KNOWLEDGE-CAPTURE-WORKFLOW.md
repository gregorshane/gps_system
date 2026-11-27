# Workflow: Knowledge Capture & Synthesis

This workflow defines the standards for capturing durable knowledge into ARCH without cluttering the vault with conversational noise or redundant transcripts.

---

## 1. Capture Outcomes, Not Transcripts

ARCH is designed as a refined, high-signal knowledge system. It is **not** a raw chat log repository.

### What to Capture:
- **Architecture Decisions**: Why a particular library, pattern, or structure was chosen, including trade-offs.
- **Reusable Lessons**: Non-obvious debugging solutions, gotchas, framework quirks, or domain-specific insights.
- **Environment & Setup Solutions**: Workarounds for tooling issues, OS-specific path setups, or environment quirks.
- **Durable Preferences**: Established user conventions, stylistic preferences, or testing requirements.
- **Project Milestones**: Significant functional milestones reached and architectural updates.

### What NOT to Capture:
- Full conversation transcripts or chat logs.
- Intermediate AI thinking traces or step-by-step assistant replies.
- Sensitive data: Passwords, credentials, tokens, or confidential secrets.
- Temporary scratch notes, failed attempts, or throwaway debugging scripts.
- Unnecessary session-state files.
- Duplicate notes across daily folders.

---

## 2. Target Destinations in ARCH

When extracting knowledge, route each insight to its appropriate directory:

| Knowledge Type | Target Location | Format / Structure |
|---|---|---|
| **Architectural Decision** | `04-System/Decisions/` | ADR format: Context, Decision, Consequences, Status. |
| **User / Coding Preference** | `04-System/Preferences/` | Bulleted rule with rationale and examples. |
| **Technical Insight / Lesson** | `03-Knowledge/<Topic>/` | Concise topic guide (AI, Programming, Windows, Linux, General). |
| **Environment / Tooling Note** | `04-System/Environment/` | Setup guide, environment configuration, troubleshooting fix. |
| **Project Summary & Milestone** | `01-Projects/<Project>/` | Project documentation, architecture overview, task checklist. |
| **Daily Accomplishments** | `02-Journal/Daily/` | Concise list of completed tasks, logged during session closeout. |
| **Debugging / Error Investigation** | `02-Journal/Logs/` | Problem, symptoms, root cause, fix, and verification. |

---

## 3. Formatting & Linking Standards

1. **Obsidian Wiki-Links**: Use `[[Note-Name]]` syntax to link related notes and keep the knowledge graph connected.
2. **Atomic & Focused**: Keep notes focused on a single topic or decision rather than combining multiple disparate concepts into one monolithic document.
3. **No Unsolicited File Creation**: Do not create notes speculatively. Ensure information is concrete, durable, and agreed upon by the user.
