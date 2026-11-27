# FNLT & BTCI Overspeeding Daily Auditing, Peak Speed & NB/SB Direction Workflow

> [!IMPORTANT]
> **FLEET SCOPE**: This SOP and workflow are **DEDICATED TO FIRST NORTH LUZON TRANSIT (FNLT) AND BATAAN TRANSIT CO., INC. (BTCI)**.  
> It governs raw telemetry transposition into the updated **13-column master structure (Columns A through M)**, single peak speed identification with duration tiebreaking, expressway speed purging, and live Vectras WTrackLite trip playback for Northbound (NB) vs. Southbound (SB) directional verification.

---

### Authority References
- **FNLT SOP**: [SOP_FNLT_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/FNLT%20-%20BTCI%20OS%20REPORT/SOP%20FNLT/SOP_FNLT_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx)
- **BTCI SOP**: [SOP_BTCI_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/FNLT%20-%20BTCI%20OS%20REPORT/SOP%20BTCI/SOP_BTCI_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx)
- **Universal Addendum (All Fleets)**: [SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/ADENDUM%20TO%20ALL/SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx) | [[04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION|SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md]]
- **Assigned Reviewer**: **Axcel** (*Operations / Fleet Telematics Reviewer*)
- **Target Fleets**: **FNLT** (First North Luzon Transit) & **BTCI** (Bataan Transit Co., Inc.)
- **Portal URL**: `https://wtracklite2.vectras-inc.com/map.php#` (Vectras WTrackLite Fleet Tracking Portal)
- **Portal Credentials**:
  - **FNLT**: Username: `axcel_fnlt` | Password: `axcelaigemini`
  - **BTCI**: Username: `axcel_btci` | Password: `axcelaigemini`

---

## 1. Directory Structure & 7-Day Master Workbook Selection

Before beginning an audit, locate the incoming raw telemetry export and the corresponding 7-day formatted workbook using the exact paths below:

### A. FNLT Directories
1. **Raw Portal Data Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\`
   - Subfolders by Month (e.g., `\November 2026\`), daily files (e.g., `FNLT_Nov 14.xls`, `FNLT_Nov 15-16.xls`).
2. **Formatting / Master Report Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\`
   - 7-Day Master Workbook (e.g., `FNLT OS Report from November 11-17, 2026.xlsx`).

### B. BTCI Directories
1. **Raw Portal Data Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\`
   - Subfolders by Month (e.g., `\November 2026\`), daily / range files (e.g., `FNLT_Nov 14-16.xls`).
2. **Formatting / Master Report Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\`
   - 7-Day Master Workbook (e.g., `BTCI OS Report from November 11-17, 2026-AI.xlsx`).
   - Fleets / Routes: Balanga, Mariveles, Bataan corridors.

### C. Workbook Scope & Locking Discipline
- Edit **ONLY** the sheet tab matching the assigned date (e.g., `'Nov 11'`, `'Nov 14'`).
- **Never edit or modify completed historical date tabs or `'Masterlist'`.**

---

## 2. Five Critical Rules & Key Differences from Standard CISCO SOP

While the underlying raw extraction and data cleaning follow the established CISCO foundations, **five critical rules** distinguish this workflow:

1. **Single Peak Speed Only (Strictly 1 Highlight Per Bus Unit)**:
   - In CISCO, vehicles are evaluated across two separate categories (Expressway peak and Outside Expressway peak, allowing up to 2 highlights per bus).
   - In **FNLT & BTCI**, evaluate **ALL valid rows together** for that bus unit (combining Expressway and Outside Expressway). Select and highlight **ONLY ONE single row** representing the absolute highest speed in Column I.
2. **Duration Filter & Tiebreaker Rule**:
   - **Operational Duration Filter ($\ge 30$s)**: When requested by operations (as configured for active daily runs), all rows with **Duration < 30 seconds** (under `0:00:30`) are **DELETED / PURGED**, retaining only rows with **Duration >= 30 seconds**.
   - **Written SOP Baseline**: The baseline BTCI SOP states to retain all rows regardless of duration, using duration strictly for tiebreaking unless the $\ge 30$s filter is activated.
   - **Tiebreaker Rule (Universal)**: If two or more rows for the same bus unit tie at the exact same highest speed in Column I, inspect Column J (`Duration`) and select **ONLY the row with the longest (highest) duration** for yellow highlighting. Discard shorter-duration tied rows from highlighting.
3. **Expressway Speed Purge Rule ($\le 90$ kph)**:
   - For all rows classified as `'Expressway'` in Column M, inspect Column I (`Speed`).
   - If Speed $\le 90$ kph &rarr; **DELETE ROW COMPLETELY**.
   - Retain only Expressway pings strictly greater than 90 kph (**91 kph and above**).
   - Retain all `'Outside Expressway'` rows regardless of speed.
4. **Updated 13-Column Structure (Columns A to M)**:
   - A new column is inserted at Column K: **`Way (NB / SB)`**.
   - Previous Column K (`Geofence`) shifts one column right to **Column L**.
   - Previous Column L (`Remarks`) shifts one column right to **Column M**.
   - Total columns: **13 columns (A to M)**.
5. **Populate NB / SB Direction ONLY for Highlighted Peak Rows**:
   - Do **NOT** verify or enter travel direction for all rows in the sheet.
   - Log in to Vectras WTrackLite Portal and verify the green directional triangle **ONLY for the single yellow-highlighted peak speed row** of each bus unit. All non-peak rows in Column K remain blank.

---

## 3. Updated Master 13-Column Excel Structure (Columns A – M)

| Col | Header Name | Classification | Operational Description & Rule |
| :---: | :--- | :---: | :--- |
| **A** | `#` | System Raw | Sequential row numbering (`1, 2, 3...`) re-indexed after final sort &mdash; Do not delete |
| **B** | `Remarks` | System Raw | Raw event status: Displays `'Overspeeding'` for all rows &mdash; Do not modify |
| **C** | `Route` | System Raw | Assigned bus route corridor (e.g., `Alaminos`, `Cabanatuan`, `Maddela`) |
| **D** | `Bus No.` | **Primary Sort Key** | Bus body / unit number (e.g., `122`, `3368`, `88145`). **Always sort Ascending (Lowest to Highest)** |
| **E** | `Date` | System Raw | Operational date of the ping (`dd-mmm-yy`). Must match active daily sheet tab |
| **F** | `Time` | System Raw | Exact timestamp of ping detection (`h:mm AM/PM` or `hh:mm:ss`). Used to set portal playback window |
| **G** | `Coordinates` | GPS Lat / Long | Latitude & longitude pair extracted before `' - '` delimiter. Used for geofence verification |
| **H** | `Place` | System Raw | Full address string / road name extracted after `' - '` delimiter |
| **I** | `Speed` | **Peak Evaluated** | Recorded speed (kph). Purge Expressway rows $\le 90$ kph. **Highlight ONLY single highest speed per bus in YELLOW** |
| **J** | `Duration` | **Duration Filter & Tiebreaker** | Violation duration (`[h]:mm:ss`). **Purge rows < 30 seconds (retain >= 30s)**; used as tiebreaker (longest duration wins) on tied peak speeds |
| **K** | **`Way (NB / SB)`** | **NEW AUDITOR ENTRY** | **INSERTED COLUMN**: Enter `'NB'` (Northbound) or `'SB'` (Southbound) **ONLY for the yellow-highlighted peak speed row** |
| **L** | **`Geofence`** | **Shifted from Col K** | **SHIFTED RIGHT**: Enter standardized Location Acronym (e.g., `NLEX-PM`, `SCTEX-PM`, `NLEX-BU`, `AH26-NE`) |
| **M** | **`Remarks`** | **Shifted from Col L** | **SHIFTED RIGHT**: Roadway classification strictly entered as `'Expressway'` or `'Outside Expressway'` |

---

## 4. End-to-End Operational Pipeline (Phases 1 to 4)

```mermaid
flowchart TD
    A["Phase 1: Raw Data Cleaning & 13-Column Transposition"] --> B["Inspect Coordinates & Populate Col L Geofence and Col M Remarks"]
    B --> C{"Roadway & Speed Check"}
    C -- "Expressway & Speed <= 90 kph" --> D["DELETE ROW ENTIRELY"]
    C -- "Expressway & Speed >= 91 kph" --> E["RETAIN ROW"]
    C -- "Outside Expressway (Any Speed)" --> E
    E --> F["Apply Duration Purge Rule<br/>(Purge < 30 seconds; Retain >= 30 seconds)"]
    F --> G["Sort Active Sheet by Col D Bus No. Ascending"]
    G --> H["Phase 2: Single Peak Speed Selection per Bus Unit"]
    H --> I{"Multiple Rows Tied at Peak Speed?"}
    I -- "Yes (Same Peak Speed)" --> J["Inspect Col J Duration<br/>Select Row with LONGEST Duration"]
    I -- "No (Clear Peak Speed)" --> K["Select Row with Highest Speed"]
    J --> L["Highlight Col I Speed in YELLOW (Strictly 1 cell per bus)"]
    K --> L
    L --> M["Phase 3: Vectras WTrackLite Portal Playback"]
    M --> N["Filter Trip for Highlighted Peak Timestamp (-1 hr to +1 hr)"]
    N --> O["Locate Peak Point on Speed Graph & Click Map Pop-up"]
    O --> P{"Green Directional Triangle Orientation"}
    P -- "Points UPWARD (North)" --> Q["Enter 'NB' in Column K"]
    P -- "Points DOWNWARD (South)" --> R["Enter 'SB' in Column K"]
    Q --> S["Phase 4: Final Quality Check & Save Target Workbook"]
    R --> S
```

---

## 5. Detailed Step-by-Step Execution Guide

### Phase 1: Raw Telemetry Cleaning, Column Shifting & Transposition
1. **Open Master Workbook First**:
   - Access the target 7-day master report workbook in the designated reports folder.
   - Navigate strictly to the uncompleted active date tab (e.g., `'Nov 14'`).
   - **Strict Tab Lock**: Never edit or touch completed historical date tabs.
2. **Column Shifting & Formatting**:
   - Ensure Column K is inserted and reserved blank with header `'Way (NB/SB)'`.
   - Ensure Column L contains `'Geofence'` and Column M contains `'Remarks'`.
3. **Verify Coordinates & Roadway Classification**:
   - Verify coordinates in Column G against Google Maps or `Route-Geo` lookup.
   - Enter location acronym in Column L (`Geofence`) and roadway classification in Column M (`Remarks`: `'Expressway'` or `'Outside Expressway'`).
4. **Apply Expressway Speed Purge Rule ($\le 90$ kph)**:
   - Filter rows where Column M = `'Expressway'`.
   - If Column I (`Speed`) $\le 90$ kph &rarr; **DELETE ROW COMPLETELY**.
   - Retain only Expressway pings $\ge 91$ kph.
   - Keep all `'Outside Expressway'` rows regardless of speed.
5. **Apply Duration Filter Rule ($\ge 30$ seconds)**:
   - **Delete / purge all rows where Column J (`Duration`) is less than 30 seconds ($< 0:00:30$)**.
   - Retain only rows with duration of 30 seconds and above ($\ge 0:00:30$).
6. **Sort by Bus No. Ascending**:
   - Sort the active daily sheet by Column D (`Bus No.`) from Lowest to Highest (Smallest to Largest).

---

### Phase 2: Single Peak Speed Selection & Yellow Highlighting
1. **Group by Bus Unit**:
   - Evaluate all remaining rows for each bus unit (Column D) collectively (combining Expressway and Outside Expressway).
2. **Identify the Single Highest Speed**:
   - Scan Column I (`Speed`) across all rows for that bus unit to locate the maximum numerical speed.
3. **Duration Tiebreaker Rule (Equal Highest Speeds)**:
   - If two or more rows share the exact same maximum speed, compare Column J (`Duration`).
   - Select **ONLY the row with the longest (highest) duration**.
   - Discard the shorter-duration tied rows from highlighting.
4. **Highlight ONLY Column I in Yellow**:
   - Apply yellow cell fill (`#FFFF00`) exclusively to the winning speed cell in Column I.
   - **Rule of One**: Every bus unit must have **EXACTLY ONE yellow-highlighted speed cell per day**.
   - Never highlight Column J (`Duration`), Column L (`Geofence`), or Column M (`Remarks`).

---

### Phase 3: Vectras WTrackLite Portal Playback & NB/SB Direction Verification
Verify direction **ONLY for the yellow-highlighted peak speed rows**:

1. **Step 3.0 &mdash; Mandatory Map Toolbar Setting: Turn OFF Live Objects Icon**:
   - Before verifying direction, locate the vertical toolbar on the left side of the map (directly below the `+` and `-` zoom buttons).
   - Ensure the **arrow / objects toggle icon is turned OFF (GRAY / LIGHT)**, never DARK BLACK (ON).
   - Turning this icon OFF removes live moving fleet icons from the map, ensuring you view ONLY the selected bus's red route trace and green directional triangle without visual clutter.
2. **Step 3.1 &mdash; Log In to Vectras WTrackLite Portal**:
   - URL: `https://wtracklite2.vectras-inc.com/map.php#`
   - Dedicated Username: `axcel_fnlt` (for FNLT) | `axcel_btci` (for BTCI)
   - Password: `axcelaigemini`
   - Click the blue **'Login'** button.
3. **Step 3.2 &mdash; Select History Tab & Bus Object**:
   - Click the **'History'** tab on the upper-left navigation bar.
   - In the **'Object'** dropdown, select the exact bus unit / body number matching the peak speed row (e.g., `'Maddela 3368'` or `'Cabanatuan 88145'`).
4. **Step 3.3 &mdash; Select Event Date**:
   - Click the calendar picker next to **'Time from'** and select the operational date of the event.
5. **Step 3.4 &mdash; Set 'Time from' Hour & Minute (-1 Hour Buffer)**:
   - Set the starting time to **1 hour before** the peak speed timestamp (24-hour military format).
   - *Example*: If the event occurred at `18:52:09` (6:52 PM), set Hour to `'17'` or `'18'` and Minute to `'00'`.
6. **Step 3.5 &mdash; Set 'Time to' Hour & Minute (+1 Hour Buffer) & Click 'Show'**:
   - Set the ending date to the same operational date.
   - Set the ending time to **1 hour after** the peak speed timestamp (e.g., Hour `'20'`, Minute `'00'`).
   - Click **'Show'** to render the GPS track trajectory on the map.
7. **Step 3.6 &mdash; Navigate Speed Graph & Click Peak Point**:
   - Inspect the bottom Speed Graph panel (blue velocity curves).
   - Use timeline pan arrows (`<`, `>`) and zoom controls (`+`, `-`) to isolate the peak point matching the event timestamp.
   - Click directly on the peak point on the blue line to display the map pop-up callout.
8. **Step 3.7 &mdash; Determine Direction via Green Directional Triangle, Origin-to-Province Rule & Progression Trace**:
   - **THE IRON LAW (Origin-to-Province Rule)**: **Trip Origin & Destination OVERRIDES local road curvature.**
     - **Departing Metro Manila (Cubao, Avenida, Pasay, Caloocan) -> Province (Outbound)**: AUTOMATICALLY **`NB`** &mdash; even if a local peninsula road or curve makes the green triangle point downward.
     - **Returning from Province -> Metro Manila (Inbound)**: AUTOMATICALLY **`SB`**.
   - **Audit Correction Case &mdash; BTCI Bus 119 (Nov 14 @ 11:06 PM – 11:25 PM)**:
     - Route: Cubao/Manila to Mariveles, Bataan. At Lucanin, Mariveles along Roman Superhighway, the highway curves south toward the peninsula tip, causing the green triangle (Angle 193°) to point down.
     - **Mandatory Ruling**: Because the trip originated in Cubao/Manila going OUTWARD to the province, it is **AUTOMATICALLY `NB`**! (Entering SB is incorrect).
   - **Tracing Blue Lines for Sideways / Curved Roads (Pagilid)**:
     - On curved or diagonal road stretches (e.g., Tabang Spur Road, NLEX curves in Guiguinto/Bocaue), the green triangle may point diagonally or sideways.
     - **DO NOT rely on a single static point**. Trace progression by clicking a point slightly BEFORE the peak timestamp on the blue line, clicking the peak timestamp, and clicking slightly AFTER it.
     - If the vehicle's overall trip progression moves **DOWNWARD toward Metro Manila** &rarr; Record **`SB`** (e.g., **Bus 8119** on Nov 11 @ 12:09 PM at Tabang Spur Road).
     - If the vehicle's overall trip progression moves **AWAY from Metro Manila toward the province** &rarr; Record **`NB`**.

---

### Phase 4: Final Quality Checklist & Safe Saving

Before finalizing the report, verify the five quality gates:
1. **13-Column Structure**: Column K is `'Way (NB/SB)'`, Column L is `'Geofence'`, Column M is `'Remarks'`.
2. **Exactly One Peak Highlight Per Unit**: Every bus unit has strictly one yellow cell in Column I (with tiebreaker applied).
3. **Targeted NB/SB Entries**: Column K (`'NB'` or `'SB'`) is populated **ONLY on yellow-highlighted peak speed rows**; all other rows in Column K are blank.
4. **Bus No. Ascending Sort**: Entire active sheet tab is sorted strictly by Column D (`Bus No.`) ascending.
5. **Excel Process Safety (Rule 5)**: Save and close only the specific assigned workbook. Never terminate Excel (`Stop-Process -Name excel`) or issue global application exits.

---

## 6. Worked Example Decision Matrix

| Bus No. | Time | Speed | Duration | Col K (Way) | Col L / Col M | Operational Decision & Action |
| :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| `3368` | 14:10:05 | 88 kph | 0:01:45 | &mdash; | `NLEX-PM` / `Expressway` | **DELETE ROW** (Expressway speed $\le 90$ kph). |
| `3368` | 16:22:18 | 104 kph | 0:00:18 | *(Blank)* | `SCTEX-PM` / `Expressway` | Retain ($>90$ kph). Tied at 104 kph peak, but **SHORTER duration** (`0:00:18` vs `0:01:12`). Do NOT highlight; do NOT check NB/SB. |
| `3368` | 18:52:09 | **104 kph** | 0:01:12 | **NB** | `SCTEX-PM` / `Expressway` | **HIGHLIGHT SPEED YELLOW** (Wins 104 kph tie via LONGER duration). Portal check: Green triangle points UP &rarr; Enter **`NB`**. |
| `3368` | 20:05:40 | 85 kph | 0:03:10 | *(Blank)* | `AH26-NE` / `Outside Exp.` | Retain (Outside Exp.). Do NOT highlight (lower than 104 kph peak); do NOT check NB/SB. |
| `88145` | 07:09:14 | **92 kph** | 0:00:50 | **SB** | `NLEX-BU` / `Expressway` | **HIGHLIGHT SPEED YELLOW** (Single Peak Speed for Unit 88145). Portal check: Green triangle points DOWN &rarr; Enter **`SB`**. |
| `88145` | 09:15:30 | 89 kph | 0:02:05 | *(Blank)* | `AH26-NE` / `Outside Exp.` | Retain (Outside Exp.). Do NOT highlight (lower than 92 kph peak); do NOT check NB/SB. |
| `8119` | 12:09:34 | **95 kph** | 0:01:13 | **SB** | `NLEX-BU` / `Expressway` | **HIGHLIGHT SPEED YELLOW** (Single Peak Speed for Unit 8119). Sideways road (Tabang Spur): Trace blue line shows macro movement DOWNWARD toward Manila &rarr; Enter **`SB`**. |
| `119` | 23:25:04 | **98 kph** | 0:01:05 | **NB** | `ROM-BT` / `Outside Exp.` | **HIGHLIGHT SPEED YELLOW** (Single Peak Speed for Unit 119). Lucanin, Mariveles curve: Green arrow points down (Angle 193°), BUT originated from Cubao outward to Mariveles &rarr; **Origin overrides curve &rarr; Enter `NB`**. |
