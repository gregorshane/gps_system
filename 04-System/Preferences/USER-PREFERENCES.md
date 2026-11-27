# User & Coding Preferences

---

## 1. Communication Style
- **Concise & Direct**: Keep explanations sharp and focused. Avoid verbose preamble and boilerplate.
- **GitHub-Flavored Markdown**: Format responses with standard markdown formatting, tables, and fenced code blocks.
- **Clickable File Links**: Always use clickable `file://` links for workspace files and code symbols when referencing them.
- **Natural Interaction**: Understand informal, raw, and conversational requests without requiring formal prompt templates.

---

## 2. Development Discipline
- **Investigate Before Editing**: Inspect the real repository code and git history first. Never assume code based on user prompt alone.
- **Minimal Changes**: Make surgical, necessary edits only. Avoid refactoring unrelated files.
- **Source of Truth**: The active git repository is always the source of truth over notes.
- **Mode Respect**:
  - Respect `/draft` mode: no modifying file writes or mutating commands.
  - Respect `/execute` mode: implement only authorized scope and verify.
- **Documentation Integrity**: Preserve existing comments and docstrings in code unless explicitly asked to modify them.

---

## 3. GPS Operations & Requisition Documents
- **Versioned File Retention**: When creating or revising procurement letters/documents, never overwrite the existing file. Save each revision as a distinct versioned file (e.g., appending `- v2`, `- v3`, etc.) to maintain a clear audit trail and document history.
- **Letter Receiver / Addressee**: Leave blank (e.g., `Dear ____________,`) for manual designation.
- **Prepared by**: Always pre-fill with **Gregor Shane A. Nayre** (*GPS Analyst*).
- **Other Signatories**: Leave **Certified by** and **Approved by** blank (with signature lines) for manual offline routing and signing unless explicitly provided with names.
- **Provider & Standard Pricing**: Vectras (standard GPS device @ ₱4,000.00, SIM @ ₱185.00).

---

## 4. Excel & File Handling Discipline
- **Specific Workbook Targeting**: Only open, edit, and close the exact `.xlsx` file assigned to the task.
- **No Application Exiting or Process Killing**: Never run process termination commands (e.g., `Stop-Process -Name excel` or killing Excel tasks) or invoke application-wide exit/quit (`Quit()` / "Close All") because active workbooks may be open simultaneously.
- **Targeted Workbook Lifecycle**: Only save and close the specific target workbook (`$wb.Close($true)`), releasing COM references for that specific file alone while leaving the user's active Excel workspace undisturbed.
- **Strict No-Borders Rule**: For all Excel reports (telematics, overspeeding, Out of Route summaries), **DO NOT add borders** to data cells. Leave borders blank/default.

---

## 5. CISCO Overspeeding Automation Preference
- **Auto-Execution on Overspeeding Processing**: When assigned a CISCO overspeeding report workbook for processing, proceed directly to execute the standard 3-phase pipeline (location classification, Expressway <= 90 km/h purge, multi-date segregation, sorting by Bus No. ascending, and category peak speed highlighting) without requiring an intermediate draft confirmation pause, as explicitly directed by user preference ("execute palagi pag dating sa part na ito").
- **Dedicated Formatting Directory vs Protected Original Directory**:
  - **Exclusive Formatting Target**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\`  
    *Lahat ng table styling, header colors, column widths, text alignments, number formats, at peak speed yellow highlights ay EXCLUSIVELY ia-apply lamang sa directory na ito.*
  - **Protected Original Directory (Never Touch Formatting)**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Cisco Overspeeding Reports\`  
    *HUWAG NA HUWAG gagalawin o babaguhin ang formatting ng anumang workbook sa directory na ito (kabilang ang mga file na may `- ORIG`). Panatilihing buo at hindi nagagalaw ang kanilang original formatting.*

---

## 6. Out-of-Route (OFR) Scope & Fleet Isolation
- **Exclusively Five Star (FS)**: The Out-of-Route Standard Operating Procedure (`SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx`) and its processing workflow (Cartrack 8-column layout, Vectras 9-column layout, 4-level sorting, zero borders, and `Nov Vec Summ`/`Nov Car Summ` master tabs) are **DEDICATED EXCLUSIVELY TO FIVE STAR (FS)** (`C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\`).
- **Mandatory API-First Ingestion Standard (Effective 2026-11-20)**:
  - Whenever working on Out-of-Route reports for Five Star, **ALWAYS use the direct portal APIs** as the primary ingestion pathway.
  - **Cartrack API**: Query `/rest/geofences/visits` and `/rest/vehicles` directly from `https://fleetapi-ph.cartrack.com/rest` using basic credentials.
  - **Vectras API**: Query `/api/api.php` from `https://wtracklite2.vectras-inc.com/` using the authorized user API key (with workstation IP `112.203.131.160` whitelisted). Fallback to staged `.xls` files only if the server endpoint is temporarily unreachable.
- **Strict Fleet Separation**: Never apply or mix this structure with CISCO, FNLT, Bataan Transit, MDL, or other sister fleets unless explicitly instructed by Gregor.

---

## 7. Universal Auto-Execution for Routine Daily Tasks
- **Zero-Prompt Autonomous Run**: Sa lahat ng standard daily routine tasks—partikular ang **CISCO Overspeeding** at **Five Star Out-of-Route (OFR)** reports—diretso nang isasagawa ang buong execution pipeline nang hindi na humihingi ng intermediate permission, confirmation, o draft approval sa chat.
- **End-to-End Execution**: Awtomatikong basahin ang raw files, linisin/uriin ang data, i-sort ayon sa standard, ilapat ang formatting (eksklusibo sa designated AI directories), i-verify ang resulta gamit ang automated checks, at i-presenta agad ang pinal na buod.
