# MDL (Maria De Leon) Overspeeding Daily Auditing, Peak Speed, NB/SB Direction & Driver Code (D1/D2) Workflow

> [!IMPORTANT]
> **FLEET SCOPE**: This SOP and workflow are **DEDICATED TO METRO DE LUXE / MARIA DE LEON (MDL)**.  
> It governs raw telemetry transposition into the unique **15-column master structure (Columns A through O)**, single peak speed identification with duration tiebreaking, expressway speed purging, live Vectras WTrackLite trip playback for Northbound (NB) vs. Southbound (SB) directional verification, and Driver Code (`D1` vs. `D2`) tagging based on the San Fernando, La Union reliever checkpoint.

---

### Authority References
- **MDL SOP**: [SOP_MDL_Telemetry_Peak_Speed_NBSB_and_Driver_Code_Guide_Complete-v2.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/MDL%20OS%20REPORT/SOP_MDL_Telemetry_Peak_Speed_NBSB_and_Driver_Code_Guide_Complete-v2.docx)
- **Universal Addendum (All Fleets)**: [SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/ADENDUM%20TO%20ALL/SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx) | [[04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION|SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md]]
- **Assigned Reviewer**: **Axcel** (*Operations / Fleet Telematics Reviewer*)
- **Target Fleet**: **MDL** (Maria De Leon / Metro De Luxe)
- **Portal URL**: `https://wtracklite2.vectras-inc.com/map.php#` (Vectras WTrackLite Fleet Tracking Portal)
- **Portal Credentials**: Username: `axcel_mdl` | Password: `axcelaigemini`

---

## 1. Directory Structure & 7-Day Master Workbook Selection

Before beginning an audit, locate the incoming raw telemetry export and the corresponding 7-day formatted workbook using the exact MDL paths below:

### A. MDL Directories
1. **Raw Portal Data Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\`
   - Organized into subfolders by Month (e.g., `\March 2026\`, `\November 2026\`).
2. **Formatting / Master Report Directory**:
   - `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Report\`
   - 7-Day Master Workbook (e.g., `MDL OS Report from March 25-31, 2026.xlsx` or active weekly range file).

### B. Workbook Scope & Locking Discipline
- Edit **ONLY** the sheet tab matching the assigned date (e.g., `'Nov 17'`, `'Nov 18'`).
- **Never edit or modify completed historical date tabs or `'Masterlist'`.**

---

## 2. Six Critical Rules Distinguishing MDL Workflow

1. **Unique 15-Column Layout (Columns A to O)**:
   - Includes `DriverName1` (Col C), `CodeNo` for D1/D2 (Col D), `Route` text corridor (Col E), and `BusNo` (Col F).
   - In MDL, **Column N is `'Remarks'`** (Location Acronym) and **Column O is `'Geofence'`** (Road Classification: `'Expressway'` or `'Outside Expressway'`).
2. **Single Peak Speed Only (Strictly 1 Highlight Per Bus Unit)**:
   - Evaluate **ALL valid rows together** for each bus unit (combining Expressway and Outside Expressway). Select and highlight in **Yellow (`#FFFF00`)** strictly **ONE single cell in Column K (`Speed`)**.
3. **Duration Tiebreaker Rule (Universal)**:
   - No baseline duration filtering.
   - If two or more rows tie at the exact same highest speed in Column K, inspect Column L (`Duration`) and select **ONLY the row with the longest (highest) duration**.
4. **Expressway Speed Purge Rule ($\le 90$ kph)**:
   - For all rows classified as `'Expressway'` in Column O (`Geofence`), inspect Column K (`Speed`).
   - If Speed $\le 90$ kph &rarr; **DELETE ROW COMPLETELY**.
   - Retain only Expressway pings strictly greater than 90 kph (**91 kph and above**).
   - Retain all `'Outside Expressway'` rows regardless of speed.
5. **Populate NB / SB Direction (Col M) ONLY for Peak Rows**:
   - Verify direction on Vectras Portal **ONLY for the single yellow-highlighted peak speed row** of each bus unit. All non-peak rows in Column M remain blank.
6. **Assign Driver Code D1 / D2 (Col D) ONLY for Peak Rows**:
   - Assign `'D1'` or `'D2'` in Column D **ONLY for the yellow-highlighted peak row** based on the San Fernando, La Union reliever checkpoint rule. All non-peak rows in Column D remain blank.

---

## 3. Master 15-Column Excel Structure (Columns A – O)

| Col | Header Name | Classification | Operational Description & Rule |
| :---: | :--- | :---: | :--- |
| **A** | `#` | System Raw | Sequential row numbering (`1, 2, 3...`) &mdash; Do not delete |
| **B** | `Remarks` | System Raw | Raw event status: Displays `'Overspeeding'` for all rows &mdash; Do not modify |
| **C** | `DriverName1` | System Raw | Assigned driver full name (e.g., `Soriano, Anthony Manuel Mendoza`) |
| **D** | **`CodeNo`** | **NEW DRIVER CODE** | **AUDITOR ENTRY**: Enter `'D1'` or `'D2'` **ONLY for the yellow-highlighted peak row** based on SFDO La Union checkpoint rule |
| **E** | `Route` | System Raw | Assigned bus route corridor in words (e.g., `Dagupan`, `San Carlos`, `Laoag`, `Vigan`) |
| **F** | **`BusNo`** | **Primary Sort Key** | MDL bus body / unit number (e.g., `100`, `101`). **Always sort Ascending (Lowest to Highest)** |
| **G** | `Date` | System Raw | Operational date of the ping (`dd-mmm-yy` or `mm/dd/yyyy`). Must match active daily sheet tab |
| **H** | `Time` | System Raw | Exact timestamp of ping detection (`h:mm:ss`). Used to set portal playback window |
| **I** | `Coordinates` | GPS Lat / Long | Latitude & longitude pair. Used for geofence verification |
| **J** | `Place` | System Raw | Full address string / road name extracted from raw telematics |
| **K** | **`Speed`** | **Peak Evaluated** | Recorded speed (kph). Purge Expressway rows $\le 90$ kph. **Highlight ONLY single highest speed per bus in YELLOW** |
| **L** | **`Duration`** | **Tiebreaker Only** | Violation duration (`[h]:mm:ss`). Used as tiebreaker (longest duration wins) on tied peak speeds; no baseline filtering |
| **M** | **`NB/SB`** | **AUDITOR ENTRY** | Enter `'NB'` (Northbound) or `'SB'` (Southbound) **ONLY for the yellow-highlighted peak speed row** |
| **N** | **`Remarks`** | **AUDITOR ENTRY** | **Location Acronym**: Enter standardized acronym (e.g., `MAH-LU`, `MAH-IS`, `NLEX-PM`, `SCTEX-PM`, `TPLEX-TP`) |
| **O** | **`Geofence`** | **AUDITOR ENTRY** | **Road Classification**: Enter strictly `'Expressway'` or `'Outside Expressway'` |

---

## 4. Driver Code Rule: D1 vs. D2 Checkpoint (San Fernando, La Union)

MDL drivers swap/relieve at the Bataan Transit compound in San Fernando, La Union. Tagging is based strictly on vehicle progression relative to this checkpoint:

### Checkpoint Coordinates & Landmark
- **Checkpoint Landmark**: `Bataan Transit, SFDO La Union`
- **Address**: Quezon Avenue, Agtarap Compound, San Fernando, La Union, Ilocos Region, 2500
- **GPS Coordinates**: `16.627353 °, 120.317670 °`

```mermaid
flowchart TD
    A["Locate Peak Event on Speed Graph"] --> B{"Determine Direction (Col M)"}
    B -- "Southbound (SB) - Heading to Manila" --> C{"Has the bus reached / passed SFDO La Union?"}
    C -- "No (Still North: Ilocos Norte, Ilocos Sur, Balaoan, Bacnotan)" --> D["Tag Column D as 'D1'"]
    C -- "Yes (Passed SFDO: Bauang, Pangasinan, Tarlac, Pampanga, Manila)" --> E["Tag Column D as 'D2'"]
    B -- "Northbound (NB) - Heading to Ilocos" --> F{"Has the bus reached / passed SFDO La Union?"}
    F -- "No (Coming from Manila/South, still south of San Fernando)" --> G["Tag Column D as 'D1'"]
    F -- "Yes (Passed SFDO: heading north through San Juan, Bacnotan, Ilocos)" --> H["Tag Column D as 'D2'"]
```

### Universal Rule of Thumb
- **`D1`**: Any overspeeding event occurring **BEFORE** the bus reaches `Bataan Transit, SFDO La Union` along its trip.
- **`D2`**: Any overspeeding event occurring **AFTER / ONCE** the bus has passed `Bataan Transit, SFDO La Union` along its trip.

---

## 5. End-to-End Operational Workflow

### Phase 1: Raw Telemetry Cleaning & Alignment
1. Open active Month subfolder in `MDL Overspeeding Portal 2026` to get raw telemetry.
2. Open active 7-day master workbook in `MDL Overspeeding Report` on the specific uncompleted date tab.
3. Check coordinates in Column I; enter Location Acronym in Column N (`Remarks`) and Road Classification in Column O (`Geofence`: `'Expressway'` or `'Outside Expressway'`).
4. Apply Expressway Speed Purge: For rows where Column O = `'Expressway'`, if Column K (`Speed`) $\le 90$ kph &rarr; **DELETE ROW**. Retain all Outside Expressway rows.
5. Sort sheet by Column F (`BusNo`) from Lowest to Highest (Ascending).

### Phase 2: Single Peak Speed Selection (with Duration Tiebreaker)
1. Group rows by Column F (`BusNo`).
2. Identify the single highest numerical speed across all valid rows (Expressway and Outside Expressway combined).
3. If two or more rows tie at the exact highest speed, compare Column L (`Duration`) &mdash; select **ONLY the row with the longest duration**.
4. Apply Yellow cell fill (`#FFFF00`) exclusively to the winning speed cell in Column K. Exactly one yellow fill per bus unit.

### Phase 3: Vectras WTrackLite Portal Playback
1. Turn **OFF** the live objects toggle icon on the vertical map toolbar below the zoom buttons (must be **GRAY / LIGHT**, never dark black).
2. Log in using dedicated MDL credentials: `axcel_mdl` / `axcelaigemini`.
3. Go to **History** tab &rarr; select bus object (e.g. `Laoag 100`) &rarr; set date &rarr; set 2-hour window (-1 hr before event to +1 hr after event) &rarr; click **Show**.
4. Click peak point on blue speed graph line:
   - Green triangle pointing UPWARD &rarr; Enter **`NB`** in Column M.
   - Green triangle pointing DOWNWARD &rarr; Enter **`SB`** in Column M.
   - For curved/sideways stretches (e.g. La Union coastal curves), trace sequentially before, peak, and after to determine macro trajectory toward Metro Manila (`SB`) or Northern Luzon (`NB`).
5. Verify position relative to `Bataan Transit, SFDO La Union` (`16.627353 °, 120.317670 °`):
   - Ping occurred before reaching checkpoint &rarr; Enter **`D1`** in Column D.
   - Ping occurred after passing checkpoint &rarr; Enter **`D2`** in Column D.

### Phase 4: Final Quality Check & Safe Saving
1. Confirm Column D (`CodeNo`) and Column M (`NB/SB`) are populated **ONLY on yellow-highlighted peak rows**; all other rows are blank.
2. Confirm Column F (`BusNo`) is sorted Ascending.
3. Save active workbook (`Ctrl + S`), release COM references, never kill Excel processes.

---

## 6. Worked Example Decision Matrix

| BusNo (Col F) | CodeNo (Col D) | Route (Col E) | Time (Col H) | Speed (Col K) | Duration (Col L) | NB/SB (Col M) | Remarks (Col N) / Geofence (Col O) | Operational Action & Reason |
| :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| `100` | &mdash; | Dagupan | 06:15:10 | 88 kph | 0:01:20 | &mdash; | `NLEX-PM` / `Expressway` | **DELETE ROW** (Expressway speed $\le 90$ kph). |
| `100` | **D1** | Laoag | 07:27:23 | **104 kph** | 0:00:34 | **SB** | `MAH-LU` / `Outside Exp.` | **HIGHLIGHT SPEED YELLOW** (Single Peak). Balaoan, LU moving down (SB), before SFDO checkpoint &rarr; **`SB`** & **`D1`**. |
| `100` | *(Blank)* | San Carlos | 11:40:05 | 95 kph | 0:01:10 | *(Blank)* | `TPLEX-TP` / `Expressway` | Retain ($>90$ kph). Lower than 104 kph peak. Leave CodeNo and NB/SB blank. |
| `101` | *(Blank)* | Dagupan | 08:10:00 | 101 kph | 0:00:20 | *(Blank)* | `MAH-IS` / `Outside Exp.` | Retain. Tied at 101 kph peak, but **SHORTER duration** (`0:00:20` vs `0:00:45`). Do NOT highlight; leave blank. |
| `101` | **D2** | Laoag | 14:25:00 | **101 kph** | 0:00:45 | **NB** | `MAH-IS` / `Outside Exp.` | **HIGHLIGHT SPEED YELLOW** (Wins 101 kph tie via LONGER duration). San Juan, Ilocos Sur moving up (NB), past SFDO checkpoint &rarr; **`NB`** & **`D2`**. |
