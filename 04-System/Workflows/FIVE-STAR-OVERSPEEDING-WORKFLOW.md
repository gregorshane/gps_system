# Five Star Overspeeding Daily & Weekly Processing Workflow

> [!IMPORTANT]
> **COMPANY SCOPE**: This SOP and workflow are **DEDICATED EXCLUSIVELY TO FIVE STAR BUS COMPANY (FS)**.  
> Five Star telemetry covers **BOTH Vectras and Cartrack** GPS providers.  
> **Assigned Reviewer**: **Axcel** (*Operations / Fleet Telematics Reviewer*)  
> **Source Authority**: [SOP_Five_Star_Overspeeding_Workflow-v1.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/FS%20OVERSPEEDING/SOP_Five_Star_Overspeeding_Workflow-v1.docx)  
> **Execution Policy**: Pre-Approved Daily Routine

---

## 1. Directory Structure & File Locations

### Master Weekly Report Files (Destination)
- **Folder**: `C:\Hazel File\Report\Overspeeding\OVERSPEEDING FS\FS Reports\AI Works\FS Overspeeding Report\November 2026\`
- **Target Workbook Naming**: `FS OS Report from [Date Range]-AI.xlsx` (e.g. `FS OS Report from November 02-08, 2026-AI.xlsx`, `FS OS Report from November 09-15, 2026-AI.xlsx`, `FS OS Report from November 16-22, 2026-AI.xlsx`)
- **Structure**: Protected `'Masterlist'` driver reference tab + individual daily tabs (e.g., `'Nov 02'` through `'Nov 08'`).

### Raw Source Files Directory (Portal Exports)
- **Folder**: `C:\Hazel File\Report\Overspeeding\OVERSPEEDING FS\FS Reports\AI Works\FS Overspeeding Portal 2026\November 2026\`
- **Providers**: **Vectras** (`.xls` HTML tables) & **Cartrack** (`.xlsx` / `.csv`)

---

## 2. Protected Tabs & Same-Day Multi-Provider Append Rules

1. **NON-DESTRUCTIVE SAME-DAY MULTI-PROVIDER APPEND RULE (Vectras & Cartrack)**:
   - Dahil ang Five Star ay may dalawang GPS providers (**Vectras** at **Cartrack**), ang mga daily telemetry exports para sa parehong petsa ay pinoproseso nang magkasunod (e.g. Cartrack muna bago Vectras, o bise bersa).
   - **READ BEFORE WRITE**: Kapag may umiiral nang daily sheet tab (e.g., `'Nov 15'`) na naglalaman na ng data mula sa unang provider, **HUWAG I-DELETE O I-OVERWRITE**. I-load muna sa memory ang lahat ng existing rows.
   - **COMPOSITE KEY DEDUPLICATION**: Bago mag-append, mag-deduplicate gamit ang composite key:
     $$\text{Key} = [\text{Provider (Col F)} + \text{Bus No. (Col E)} + \text{Date (Col G)} + \text{Time (Col H)} + \text{Speed (Col J)}]$$
     Tinitiyak nito na ang magkaibang providers (Cartrack at Vectras) ay laging magkasama at mag-coexist, habang naiiwasan ang double-entry kung muling i-upload ang parehong file.
   - **RE-SORT, RE-INDEX & PEAK RECALCULATION**: Pagkatapos i-merge ang dalawang provider, i-apply muli ang 4-level sorting (Line &rarr; Route &rarr; Bus No. &rarr; Time), i-reindex ang Column A (`#`) mula `1` hanggang `N`, at muling suriin ang Yellow (`#FFFF00`) peak speed highlights sa Column J para sa pinagsamang dataset.
2. **STRICT LOCK RULE**:
   - Huwag kailanman baguhin, i-sort muli, o burahin ang `'Masterlist'` reference tab o mga naunang natapos nang weekly tabs.

---

## 3. Worksheets & Column Layout (18 Columns: A through R)

| Col | Header Name | Description & Action |
| :---: | :--- | :--- |
| **A** | `#` | Sequential row numbering (`1, 2, 3...`) re-indexed after 4-level sort |
| **B** | `Remarks` | Constant event type: displays **`Overspeeding`** |
| **C** | `Line` | Operational division / line (e.g. `Cagayan`, `Dagupan`, `Nueva Ecija`, `Western`) |
| **D** | `Route` | Assigned corridor (e.g. `Tuguegarao`, `San Carlos`, `Alaminos`, `Cabanatuan`) |
| **E** | `Bus No.` | Five Star bus unit number (e.g. `101`, `8119`) |
| **F** | `Provider` | GPS telemetry source: strictly **`Vectras`** or **`Cartrack`** |
| **G** | `Date` | Operational date formatted as `dd-mmm-yy` (e.g. `02-Nov-26`) |
| **H** | `Time` | Detection timestamp formatted as `h:mm:ss AM/PM` |
| **I** | `Place` | Full address string / road location from telemetry ping |
| **J** | `Speed` | Top recorded speed as pure integer (e.g. `95`). **SUBJECT TO PEAK YELLOW HIGHLIGHT** |
| **K** | `Duration` | Violation duration formatted strictly as `[h]:mm:ss`. Used as tiebreaker |
| **L** | `Ave. Speed` | Speed bracket classification (e.g. `'81 kph - 90 kph'`, `'91 kph - 100 kph'`) |
| **M** | `Geofence` | Roadway category remarks: strictly **`Expressway`**, **`Outside Expressway`**, or **`Skyway`** |
| **N** | `Geofence 2` | Specific geofence zone / acronym code (e.g. **`MAH-NE`**, **`SCTEX-T`**, **`NLEX-P`**, **`SKYWAY-QC`**) |
| **O** | `Event Time` | Period indicator: **`AM`** or **`PM`** derived from Time |
| **P** | `Days` | Three-letter day of week abbreviation (e.g. `Mon`, `Tue`, `Wed`) |
| **Q** | `NB/SB` | **MANDATORY FOR ALL ROWS**: Travel direction strictly **`NB`** or **`SB`** |
| **R** | `Coordinates` | **MANDATORY FOR ALL ROWS**: Exact GPS coordinates pair (e.g. `15.186247 °, 120.600820 °`) |

---

## 4. Mandatory Retention & Qualification Filters

Authority: `System_Dev_Bug_Report_FS_Overspeeding_Nov24_QA-v1.docx` & `System_Dev_Addendum_FS_Overspeeding_SameDay_Append-v1.docx`

Bago i-finalize ang bawat araw, ilapat ang opisyal na Five Star road qualification filters:
1. **Expressway Records (NLEX, SCTEX, TPLEX, CLLEX)**:
   - **Speed Threshold**: $\ge 81\text{ kph}$
   - **Duration Threshold**: $\ge 30\text{ seconds}$ (`0:00:30` pataas)
   - I-purge ang lahat ng Expressway records na may Speed $< 81\text{ kph}$ o Duration $< 30\text{s}$.
2. **Skyway Records (Metro Manila Skyway Stage 1-3, NAIAX)**:
   - **Speed Threshold**: $\ge 61\text{ kph}$
   - **Duration Threshold**: $\ge 30\text{ seconds}$ (`0:00:30` pataas)
   - I-purge ang lahat ng Skyway records na may Speed $< 61\text{ kph}$ o Duration $< 30\text{s}$.
3. **Outside Expressway Records (National/Provincial Highways & Local Roads)**:
   - **Speed Threshold**: $\ge 81\text{ kph}$
   - **Duration Threshold**: $> 1\text{ minute}$ (`> 0:01:00` / $61+\text{ seconds}$)
   - I-purge ang lahat ng Outside Expressway records na may Speed $< 81\text{ kph}$ o Duration $\le 1\text{ min}$ ($\le 60\text{s}$).

---

## 5. Travel Direction (NB/SB) & Coordinates Population (Cols Q & R)

> [!IMPORTANT]
> **100% COVERAGE**: Sa Five Star Overspeeding report, **BAWAT NAIWANG RECORD (EVERY SURVIVING ROW)** ay dapat may nakalagay na **`NB` o `SB`** sa Column Q at exact **`Coordinates`** sa Column R (o malinis na address kung coordinates are omitted in portal export).

- **Coordinates (Col R)**: Kunin ang exact latitude at longitude pair mula sa telemetry ping (e.g. `15.186247 °, 120.600820 °`). Kung walang raw coordinates sa export, panatilihing blangko o ilagay ang raw ping coordinates kung available.
- **Direction (Col Q)**:
  - **GPS Trajectory Progression**: Kung may latitude/longitude, suriin ang surrounding $\pm 45$-minute window delta at daily progression.
  - **Corridor Geographic Progression (Address-Based)**: Kung walang numeric GPS coordinates sa export, gamitin ang hierarchical provincial corridor ranking (Metro Manila $\rightarrow$ Bulacan $\rightarrow$ Pampanga $\rightarrow$ Tarlac $\rightarrow$ Pangasinan / Nueva Ecija $\rightarrow$ Cagayan).
    - Pataas ang corridor latitude progression $\rightarrow$ **`NB`**
    - Pababa ang corridor latitude progression patungong Metro Manila $\rightarrow$ **`SB`**
  - **SOP Origin / Destination Rule**:
    - Anumang biyaheng galing Cubao/Manila patungong probinsya ay awtomatikong **`NB`**.
    - Biyaheng pabalik sa Manila mula probinsya ay awtomatikong **`SB`**.

---

## 6. Mandatory 4-Level Sorting

I-sort ang bawat daily sheet bago i-finalize:
1. **Priority 1**: Column C (`Line`) — Alphabetical (A to Z)
2. **Priority 2**: Column D (`Route`) — Alphabetical (A to Z)
3. **Priority 3**: Column E (`Bus No.`) — Numerical (Lowest to Highest)
4. **Priority 4**: Column H (`Time`) — Chronological (Earliest to Latest)
5. **Re-index Column A (#)**: Pagkatapos mag-sort, numeruhan ang Column A mula `1` hanggang `N` nang tuloy-tuloy.

---

## 7. Dual-Category Peak Speed Highlighting (Column J Only)

Para sa bawat bus unit kada araw, hiwalay na suriin ang dalawang kategorya:

### [Category A] Expressway (Col M = 'Expressway')
- Suriin ang lahat ng surviving Expressway records ng bus unit.
- Tukuyin ang pinakamataas na Speed sa Column J.
- **Tiebreaker**: Kung tabla ang pinakamataas na bilis, piliin ang row na may pinakamatagal na Duration sa Column K.
- **Highlight**: Kulayan ng **YELLOW (`#FFFF00`)** ang cell ng Speed sa **Column J lamang**.

### [Category B] Outside Expressway (Col M = 'Outside Expressway')
- Suriin ang lahat ng surviving Outside Expressway records ng bus unit.
- Tukuyin ang pinakamataas na Speed sa Column J.
- **Tiebreaker**: Kung tabla ang pinakamataas na bilis, piliin ang row na may pinakamatagal na Duration sa Column K.
- **Highlight**: Kulayan ng **YELLOW (`#FFFF00`)** ang cell ng Speed sa **Column J lamang**.

> [!CAUTION]
> - **Maximum 2 Highlights kada Bus bawat Araw**: Isa para sa Expressway at isa para sa Outside Expressway.
> - **STRICT RESTRICTION**: Column J (Speed) lamang ang kukulayan ng yellow. Huwag kukulayan ang Duration, Geofence, NB/SB, o Coordinates.

---

## 8. Operational & Excel Discipline Checklist for Axcel

| Rule / Requirement | Operational Standard |
| :--- | :--- |
| **Same-Day Append** | Non-destructive append & merge para sa Cartrack + Vectras sa parehong date tab |
| **Composite Deduplication** | Provider + Bus No. + Date + Time + Speed composite key deduplication |
| **Masterlist Tab** | Strictly locked; huwag galawin o i-sort |
| **18 Columns Complete** | Columns A through R naroroon, kasama ang Col R Coordinates |
| **Expressway Filter** | $\ge 81\text{ kph}$ at $\ge 30\text{ sec}$ |
| **Skyway Filter** | $\ge 61\text{ kph}$ at $\ge 30\text{ sec}$ |
| **Outside Expressway Filter** | $\ge 81\text{ kph}$ at $> 60\text{ sec}$ ($> 1\text{ min}$) |
| **NB/SB & Coords Coverage** | 100% ng surviving rows may Col Q (NB/SB) gamit ang Corridor Progression / GPS |
| **Peak Highlights** | Column J lamang ang naka-yellow (#FFFF00); max 2 kada bus (1 Exp, 1 Outside) |
| **4-Level Sorting** | Line (A-Z) &rarr; Route (A-Z) &rarr; Bus No. (Asc) &rarr; Time (Earliest) |
| **Sequential #** | Column A re-indexed mula 1 hanggang N |
| **Excel Process Protection** | Huwag mag-Quit, huwag mag-Close All; panatilihing bukas ang ibang workbooks |
