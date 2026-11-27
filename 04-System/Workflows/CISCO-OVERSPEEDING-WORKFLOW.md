# CISCO Overspeeding Daily Auditing & Processing Workflow

> [!IMPORTANT]
> **COMPANY SCOPE**: This SOP and workflow are **DEDICATED EXCLUSIVELY TO CISCO FLEET (SQBLI & LCTI)**.  
> It covers end-to-end portal extraction, 12-column transposition, dynamic 7-day weekly file selection, existing date skip checks, expressway speed purging, 3-level multi-key sorting, and category-separated peak speed highlighting.

---

### Authority Reference
- **Source Document**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\CISCO OVERSPEEDING\SOP_CISCO_End_to_End_Overspeeding_Workflow_11162026-Latest.docx` (Updated: 2026-11-16)
- **Universal Addendum (All Fleets)**: [SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/ADENDUM%20TO%20ALL/SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx) | [[04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION|SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md]]
- **Supersedes**: `SOP_CISCO_End_to_End_Overspeeding_Workflow_11162026.docx` and `SOP_CISCO_Route_and_Speed_Analysis_Final Instruction_11102026.docx`
- **Assigned Company / Fleet**: **CISCO Bus Operations (SQBLI & LCTI)**
- **Assigned Reviewer**: **Axcel** (*Operations / Telematics Reviewer*)

---

## 1. Directory Structure & Dynamic 7-Day File Selection

### Raw Source Directory (Incoming Telemetry Portal Exports)
- **Base Path**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\`
- **Structure**: Organized into Month Subfolders (e.g., `\November\`, `\December\`).
- **Contents**: Daily/multi-day raw overspeeding telemetry portal workbooks (`.xlsx` / `.xls`).

### Master Reports Directory (7-Day Weekly Master Workbooks)
- **Path**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\`
- **7-Day Rolling Cycle Naming Convention**:
  - **Cycle 1 (Nov 05 to Nov 11)**: `SQBLI & LCTI OS_Nov 05-11, 2026.xlsx`
  - **Cycle 2 (Nov 12 to Nov 18)**: `SQBLI & LCTI OS_Nov 12-18, 2026.xlsx`
  - **Cycle 3 (Nov 19 to Nov 25)**: `SQBLI & LCTI OS_Nov 19-25, 2026.xlsx` *(Automatically transition here once Nov 19 begins)*

> [!WARNING]
> **FORMATTING TARGET RESTRICTION**:
> - **ONLY apply formatting** (custom headers, column dimensions, number formatting, center alignments, and yellow peak highlights) to workbooks located in:  
>   `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\`
> - **DO NOT TOUCH FORMATTING** in the master/manual directory:  
>   `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Cisco Overspeeding Reports\`  
>   Never overwrite or alter formatting on files in that directory (such as `* - ORIG.xlsx`).

> [!CAUTION]
> **STRICT SHEET LOCK RULE (Never Touch Existing Tabs)**:  
> Master weekly workbooks contain previously audited daily tabs (e.g., `'Nov 12'`, `'Nov 13'`).  
> **DO NOT** edit, reformat, re-sort, or touch any existing/historical daily sheets or lookup sheets (`'Route-Geo'`, `'Sheet1'`). Work strictly on the assigned active date tab.

---

## 2. Standard 12-Column Excel Structure (Columns A to L)

| Col | Header Name | Classification | Operational Description & Rule |
| :---: | :--- | :---: | :--- |
| **A** | `#` | System Raw | Sequential row numbering (`1, 2, 3...`) re-indexed after final sort &mdash; Do not delete |
| **B** | `Remarks` | System Raw | Raw event status: Displays `'Overspeeding'` for all rows &mdash; Do not modify |
| **C** | `Route` | System Raw / Key | Assigned bus route corridor (e.g., `Alaminos`, `Sta Cruz`). **Primary sort key (A &rarr; Z)** |
| **D** | `Bus No.` | System Raw / Key | CISCO bus unit number (e.g., `122`). **Secondary sort key (Ascending)** |
| **E** | `Date` | System Raw | Operational date of ping (`dd-mmm-yy`). Dictates target cycle file & tab |
| **F** | `Time` | System Raw / Key | Detection timestamp (`h:mm AM/PM`). **Tertiary sort key (Chronological)** |
| **G** | `Coordinates` | System Raw | Raw GPS coordinates (`Latitude, Longitude`). Extracted before `' - '` delimiter |
| **H** | `Place` | System Raw | Raw address/road string from telematics. Extracted after `' - '` delimiter |
| **I** | `Speed` | Evaluated Metric | Vehicle recorded speed (km/h integer). **Purge if Expressway $\le 90$; Highlight peak in yellow** |
| **J** | `Duration` | Telemetry Metric | Violation duration formatted as `[h]:mm:ss`. **Used strictly as tiebreaker for peak speed** |
| **K** | `Geofence` | **Auditor Entry** | Standardized Location Acronym (e.g., `NLEX-PM`, `SCTEX-PM`, `AH26-NE`) |
| **L** | `Remarks` | **Auditor Entry** | Road Classification: Strictly enter `'Expressway'` or `'Outside Expressway'` |

---

## 3. Five-Phase End-to-End Execution Pipeline

```mermaid
flowchart TD
    A["Phase 0: Pre-Check Master Workbook Tabs"] --> B{"Target Date Tab Already Exists?"}
    B -- "Yes (e.g., 'Nov 16' present)" --> C["SKIP DATE COMPLETELY<br/>Do not overwrite / duplicate"]
    B -- "No" --> D["Phase 1: Raw Portal Extraction & Transposition"]
    D --> E["Phase 2: Mandatory Duration & Speed Filtering"]
    E --> F{"Duration Filter (All Rows)"}
    F -- "Duration <= 1 min (<= 0:01:00)" --> G["DELETE ROW COMPLETELY"]
    F -- "Duration > 1 min (0:01:01+)" --> H{"Road Type & Speed"}
    H -- "Expressway & Speed <= 90 kph" --> G
    H -- "Expressway & Speed >= 91 kph" --> I["RETAIN ROW"]
    H -- "Outside Expressway (> 1 min)" --> I
    I --> J["Phase 3: 3-Level Multi-Key Sort & Renumbering<br/>1. Route A-Z -> 2. Bus No. -> 3. Time"]
    J --> K["Phase 4: Category-Separated Peak Highlighting<br/>Expressway Peak & Outside Peak (Col I Only)"]
    K --> L["Save to 7-Day Master Workbook<br/>(AI Reports Directory Only)"]
```

### Phase 0: Pre-Check for Existing Date Sheets (Mandatory Skip Rule)
1. **Open Master Workbook First**: Inspect the active 7-day master workbook in `...\AI REPORTS\Cisco Overspeeding Reports\`.
2. **Inspect Existing Daily Tabs**: Review sheet names (e.g., `'Nov 12'`, `'Nov 13'`, `'Nov 14'`, `'Nov 15'`, `'Nov 16'`).
3. **MANDATORY SKIP RULE**:
   - If a daily tab for the target date **ALREADY EXISTS**, **DO NOT** recreate, overwrite, duplicate, or re-process that date &mdash; **skip it completely**.
   - If a raw portal export covers consecutive dates (e.g., Nov 16 and Nov 17) and `'Nov 16'` already exists as a tab, discard/ignore the Nov 16 records and process **ONLY Nov 17**.

### Phase 1: Monthly Folder Navigation & Raw Transposition
1. **Navigate to Month Subfolder**: Open `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\<Month>\` (e.g., `\November\`).
2. **Transpose Vehicle Blocks**: For each vehicle block (`'Object: [Route] [Bus No.]'`), extract:
   - `Route` (Col C): Text prefix before space/number (e.g., `Alaminos 131` &rarr; `Alaminos`).
   - `Bus No.` (Col D): Numeric suffix (e.g., `131`).
3. **Split Date & Time**: From raw `Start` timestamp, extract Date (`dd-mmm-yy`) into Col E and Time (`h:mm AM/PM`) into Col F.
4. **Split Coordinates & Place**: Split `Overspeed position` at `' - '` into Coordinates (Col G) and Place (Col H).
5. **Standardize Speed & Duration**:
   - `Speed` (Col I): Strip `' kph'` suffix to leave numeric integer.
   - `Duration` (Col J): Convert text strings (`'1 min 9 s'`, `'20 s'`) to clean Excel time formatted strictly as `[h]:mm:ss` (e.g., `0:01:09`, `0:00:20`) &mdash; never leave raw 'min' or 's' letters.

### Phase 2: Geofence Coding, Mandatory Duration & Speed Filtering & Workbook Placement
1. **Auditor Tagging**:
   - Column K (`Geofence`): Standardized Acronym from `'Route-Geo'` or Maps (e.g., `SCTEX-PM`, `NLEX-PM`, `NLEX-BU`, `TPLEX-T`, `MAH-NE`).
   - Column L (`Remarks`): Strictly `'Expressway'` or `'Outside Expressway'`.
2. **MANDATORY FILTER RULE 1 — Duration Above 1 Minute Only (All Records)**:
   - Inspect Column J (`Duration`) across **ALL rows** (both `'Expressway'` and `'Outside Expressway'`).
   - **DELETE all rows** where Duration is 1 minute or below ($\le$ `0:01:00`, such as `0:00:45` or `0:01:00` exact).
   - **ONLY records strictly GREATER than 1 minute** (`0:01:01` and above) may remain in the report.
3. **MANDATORY FILTER RULE 2 — Expressway Speed $\ge 91$ kph Only**:
   - For all rows tagged as `'Expressway'` in Column L:
     - If Column I (`Speed`) $\le 90$ kph (e.g., 80–90 kph) &rarr; **DELETE ROW ENTIRELY**.
     - Only Expressway records **$\ge 91$ kph** are retained.
   - For rows tagged as `'Outside Expressway'`, retain all records provided their Duration is $> 1$ minute.

### Phase 3: Three-Level Multi-Key Sorting & Sequential Numbering
On each newly created daily sheet tab, execute the **Mandatory 3-Level Custom Sort**:
1. **Primary Sort**: Column C (`Route`) &mdash; **Alphabetical (A to Z)**
2. **Secondary Sort**: Column D (`Bus No.`) &mdash; **Numerical (Lowest to Highest / Smallest to Largest)**
3. **Tertiary Sort**: Column F (`Time`) &mdash; **Chronological (Oldest to Newest / Earliest to Latest)**
4. **Re-index Column A (`#`)**: Once sorted, update Column A (`#`) sequentially from **`1` to `N`** with zero gaps.

### Phase 4: Category-Separated Peak Speed Highlighting (Column I Only)
Evaluate every bus unit independently across **TWO SEPARATE CATEGORIES**:

#### [Evaluation A] Expressway Category (`Col L` = `'Expressway'`)
- Identify the **HIGHEST SPEED** in Column I among that bus's retained Expressway records ($> 90$ km/h).
- **Tiebreaker**: If multiple records share the highest speed, select the row with the **longest duration** in Column J.
- **Action**: Highlight only that single winning speed cell in **Column I with YELLOW fill (`#FFFF00`)**.

#### [Evaluation B] Outside Expressway Category (`Col L` = `'Outside Expressway'`)
- Identify the **HIGHEST SPEED** in Column I among that bus's Outside Expressway records.
- **Tiebreaker**: If multiple records share the highest speed, select the row with the **longest duration** in Column J.
- **Action**: Highlight only that single winning speed cell in **Column I with YELLOW fill (`#FFFF00`)**.

> [!IMPORTANT]
> **MAXIMUM TWO HIGHLIGHTS PER BUS PER DAY**:  
> A bus unit will have at most **TWO** highlighted speed cells per day &mdash; one for Expressway (if any) and one for Outside Expressway (if any).  
> **STRICT COLUMN RESTRICTION**: Only highlight cells in **Column I (`Speed`)**. Never highlight Duration (Col J), Geofence (Col K), Remarks (Col L), or any other column.

---

## 4. Worked Example Matrix (Sorted by Route A–Z &rarr; Bus No. &rarr; Time)

| Col A (`#`) | Col C (`Route`) | Col D (`Bus No.`) | Col F (`Time`) | Col I (`Speed`) | Col J (`Duration`) | Col K (`Geofence`) | Col L (`Remarks`) & Auditor Action |
| :---: | :--- | :---: | :---: | :---: | :---: | :--- | :--- |
| &mdash; | Alaminos | 131 | 8:21 AM | 89 | 0:01:09 | NLEX-PM | Expressway &rarr; **DELETE ROW** (Speed $\le 90$ km/h) |
| **1** | Alaminos | 131 | 10:15 AM | **96** | 0:01:45 | NLEX-PM | Expressway &rarr; **HIGHLIGHT YELLOW** (Peak Expressway Speed) |
| **2** | Alaminos | 132 | 9:05 AM | **92** | 0:00:50 | SCTEX-PM | Expressway &rarr; **HIGHLIGHT YELLOW** (Peak Expressway Speed) |
| **3** | Sta Cruz | 108 | 5:09 AM | **100** | 0:01:31 | NLEX-PM | Expressway &rarr; **HIGHLIGHT YELLOW** (Peak Expressway Speed) |
| **4** | Sta Cruz | 121 | 4:19 AM | 93 | 0:01:30 | SRH-PA | Outside Expressway &rarr; Retained, No highlight (Lower than peak) |
| **5** | Sta Cruz | 121 | 4:21 AM | **94** | 0:01:01 | SRH-PA | Outside Expressway &rarr; **HIGHLIGHT YELLOW** (Peak Outside Speed) |
| **6** | Sta Cruz | 121 | 12:34 PM | **109** | 0:02:15 | NLEX-PM | Expressway &rarr; **HIGHLIGHT YELLOW** (Peak Expressway Speed) |

---

## 5. Workspace & Excel Safety Discipline

1. **Specific File Targeting**: Open and modify only the designated weekly cycle workbook.
2. **Strict Excel Process Protection (Rule 5)**: NEVER execute `Stop-Process -Name excel` or invoke application-wide `Quit()`, as Gregor has concurrent workbooks open.
3. **Strict Lock Rule**: Never edit `'Route-Geo'`, `'Sheet1'`, or previously completed date tabs.
4. **Auto-Execution Preference**: Under User Preference Section 5 & 7, proceed directly to execute this pipeline on CISCO Overspeeding workbooks without requiring intermediate draft pauses.
