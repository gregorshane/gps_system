# GPS Out of Route (OFR) Daily Processing Workflow - Five Star (FS)

> [!IMPORTANT]
> **COMPANY SCOPE**: This SOP and workflow are **DEDICATED EXCLUSIVELY TO FIVE STAR (FS)**.  
> It does **NOT** apply to CISCO, FNLT, Bataan Transit, MDL, or other fleets.

---

### Authority Reference
- **Source Document**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FS OUT OF ROUTE\SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx`
- **Route Exemption Addendum**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FS OUT OF ROUTE\Addendum_Five_Star_Route_Exemptions_11132026.docx` (Effective 2026-11-13)
- **Universal NB / SB Addendum**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\CISCO OUT OF ROUTE\Universal_Addendum_OFR_NB_SB_Classification.docx` (Effective across all bus groups)
- **Assigned Company**: **Five Star Bus Company (FS)**

---

## 1. File Locations & Structure (Five Star Dedicated)

### Master Consolidated Report File (Static Destination)
- **Path**: `C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_[Month].xlsx`
- **Active Sheets**:
  - `[Month] Vec Summ`: Dedicated to **Five Star Vectras** events only (e.g. `Nov Vec Summ`) &mdash; **9 Columns (A to I)**.
  - `[Month] Car Summ`: Dedicated to **Five Star Cartrack** events only (e.g. `Nov Car Summ`) &mdash; **8 Columns (A to H)**.

### Raw Source Files Directory (Monthly Staging Folder)
- **Path**: `C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\[Month Year]\`
- **Naming Conventions**:
  - Cartrack: `OFR - [Date] Car.xls` (or `OFR - [DateRange] Car.xls`)
  - Vectras: `OFR - [Date] Vec.xls` (or `OFR - [DateRange] Vec.xls`)

---

## 2. Axcel Instruction & Calibration Protocol

1. **Company Isolation**: Apply strictly to Five Star files and paths under `OUT OF ROUTE - FS`. Never mix with CISCO/Bataan/FNLT/MDL reports.
2. **Trigger-Based Initiation**: Wait for explicit user assignment/instruction before processing files.
3. **Strict Date Isolation**: Exclusively process the designated date range assigned by Gregor (do not touch or process other days in the folder).
4. **Pre-Append Duplicate Check**: Verify that the designated dates are not already recorded in `[Month] Vec Summ` and `[Month] Car Summ` prior to appending.
5. **Monthly Segregation Hygiene**: Never mix prior months' records (e.g. October 28–31) in a new month's master tracker.

---

## 3. Worksheets & Column Layout Specifications

### Sheet 1: Vectras (`[Month] Vec Summ`) &mdash; 9 Columns
| Col | Field Name | Source / Rule |
| :---: | :--- | :--- |
| **A** | `#` (Index) | Sequential numbering (`1, 2, 3...`) |
| **B** | `Route` | Pure text from `Object` (e.g., `Dagupan`, `Tuguegarao`) |
| **C** | `Bus No.` | Pure numeric from `Object` (e.g., `3622`, `101`) |
| **D** | `Date` | Extracted from **`Zone in`** (`YYYY-MM-DD`) |
| **E** | `Time` | Extracted from **`Zone in`** (`HH:MM:SS`) |
| **F** | `Geofence` | Exact copy of `Zone name` |
| **G** | `Zone Position` | Exact coordinates from `Zone position` |
| **H** | `NB / SB` | Bound (`NB` / `SB` / blank for OPS) |
| **I** | `Remarks` | Operational status / OPS confirmation |

### Sheet 2: Cartrack (`[Month] Car Summ`) &mdash; 8 Columns (No Address / Position)
| Col | Field Name | Source / Rule |
| :---: | :--- | :--- |
| **A** | `#` (Index) | Sequential numbering (`1, 2, 3...`) |
| **B** | `Route` | Pure text from `Description` (e.g., `Cabanatuan`, `San Carlos`) |
| **C** | `Bus No.` | Pure numeric from `Description` (e.g., `3208`, `3454`) |
| **D** | `Date` | Extracted from **`Arrival Time`** (`YYYY-MM-DD`) |
| **E** | `Time` | Extracted from **`Arrival Time`** (`HH:MM:SS`) |
| **F** | `Geofence` | Extracted from `Geofence Name` header (**Tanging Kinakailangan**) |
| **G** | `NB / SB` | Bound (`NB` / `SB` / blank for OPS) &mdash; **Diretso sa Column G** |
| **H** | `Remarks` | Operational status / OPS confirmation &mdash; **Column H** |

> [!IMPORTANT]
> **MAHALAGANG TUNTUNIN SA CARTRACK (NO ADDRESS / POSITION NEEDED)**:  
> Para sa Cartrack (`Nov Car Summ`), **HINDI na kailangan ng Address o Position coordinates**. Tanging ang Geofence Name lamang ang kinakailangan sa Column F. Ang kasunod na Column G ay agad na `NB / SB`, at ang Column H ay `Remarks`. 8 kolum lamang ang Cartrack summary sheet.

---

## 4. Extraction & Transformation Rules

### A. Vectras (`OFR - [Date] Vec.xls` or Vectras API &rarr; `[Month] Vec Summ`)
1. **API-First Retrieval (Effective 2026-11-20)**: Query Vectras GPS-Server API (`https://wtracklite2.vectras-inc.com/api/api.php`) directly using the authorized User API key (with caller IP whitelisted). When pulling via API, extract zone entry event logs for the designated date range.
2. **100% Ingestion (No Skips)**: Extract and flatten all block records under every bus unit (including Cagayan lines `Tuguegarao 101–104`, `San Antonio 88-series`, `Anda`, `Dingalan`, etc.).
3. **Object Splitting**: From header `Object: [Route] [BusNo]`, extract alphabetic text to Col B and numeric digits to Col C.
4. **Zone In vs. Zone Out**: Strictly use **`Zone in`** for Date (Col D) and Time (Col E). Never use `Zone out`.
5. **Geofence & Position**: Copy `Zone name` to Col F and exact coordinates from `Zone position` to Col G (clean HTML entities such as `&deg;` into `°`). Required sa Vectras (9 columns total).

### B. Cartrack (`OFR - [Date] Car.xls` or Cartrack API &rarr; `[Month] Car Summ`)
1. **API-First Retrieval (Effective 2026-11-20)**: Directly query the Cartrack Philippines REST API (`https://fleetapi-ph.cartrack.com/rest/geofences/visits`) for the target date range using Basic Authentication. Query `/rest/vehicles` to map `vehicle_id` directly to route and bus numbers (`client_vehicle_description`).
2. **Out of Route Filtering**: Filter strictly for events where Geofence starts with `Out of Route - ` (e.g., `Anonas`, `Carmen Exit 1`, `Carmen Exit 2`, `CLEX`, etc.). Ignore regular terminals.
3. **Full-Length Scanning / Paginated Safeguard**: In API ingestion, iterate through all result pages (`meta.last_page`); in manual file exports, scan the entire workbook from top to bottom.
4. **Description Splitting**: Split `client_vehicle_description` / `Description` into Route (Col B) and Bus No. (Col C).
5. **Arrival Time Parsing**: Parse ISO timestamp / serial datetime to Date (Col D: `YYYY-MM-DD`) and Time (Col E: `HH:MM:SS`).
6. **Geofence Lamang (Walang Address)**: Column F is `Geofence`. No Address/Position coordinates column (8 columns total).

### C. Route-Specific Geofence Exemptions (Addendum Effective 2026-11-13)
May mga partikular na ruta sa Five Star na awtorisadong dumaan sa mga nakatalang geofence. Kapag lumabas ang mga kombinasyong ito sa raw portal export (sa Cartrack man o Vectras), **EXEMPTED** ang mga ito — ibig sabihin, **HINDI na sila kasali at huwag nang isama o i-encode sa masterfile**.

| Route | Exempted Geofence(s) | Aksyon ni Axcel sa Raw Data |
| :--- | :--- | :--- |
| **`Dingalan`** | `Out of Route - Pangatian` | **EXEMPTED** — Huwag isama / i-exclude sa pag-encode |
| **`Pantabangan`** | `Out of Route - Baluga` | **EXEMPTED** — Huwag isama / i-exclude sa pag-encode |
| **`San Jose`** | `Out of Route - Talavera`<br>`Out of Route - Sto. Niño` (o `Sto Nino`) | **EXEMPTED** — Huwag isama / i-exclude sa pag-encode |

#### Mahahalagang Paalala sa Pagpapatupad ng Exemption:
1. **Strict Route-Geofence Matching**: Ang mga exemption na ito ay para **lamang sa mga unit na may eksaktong Route na nakalista sa itaas** (`Dingalan`, `Pantabangan`, at `San Jose`). Kung ibang ruta (halimbawa: `Dagupan`, `Cabanatuan`, o `Tuguegarao`) ang pumasok sa Pangatian, Baluga, Talavera, o Sto. Niño, **itatala pa rin ito bilang normal na Out-of-Route**.
2. **Saklaw ng Providers**: Suriin ang rule na ito pareho sa Cartrack (`[Month] Car Summ`) at Vectras (`[Month] Vec Summ`) raw exports bago i-append sa masterfile.
3. **Pagpapanatili ng Main SOP**: Ang lahat ng ibang panuntunan sa main SOP (file paths, trigger-based instructions, 4-level sorting, at sequential numbering sa Column A) ay nananatiling epektibo at walang pagbabago.

### D. Universal NB / SB Classification (Effective across All Fleets)
Sa bawat Out-of-Route event bago i-finalize ang report, obligasyon nang itala ang direksyon ng biyahe:
- **`NB` (Northbound)**: Pataas / papuntang probinsya (e.g. galing Cubao, Avenida, o Pasay patungong Dagupan, Pangasinan, Tuguegarao, La Union, Cabanatuan, etc.).
- **`SB` (Southbound)**: Pababa / papuntang Metro Manila o timog (e.g. galing probinsya pabalik sa Cubao, Avenida, o Pasay).

**Eksaktong Kolum Bawat Provider:**
- **Five Star Cartrack (`Car Summ`)**: **Column G** (`NB / SB`) &mdash; walang Address column.
- **Five Star Vectras (`Vec Summ`)**: **Column H** (`NB / SB`) &mdash; kasunod ng Zone Position sa Column G.

**Pamamaraan sa Pag-alam ng Direksyon:**
1. **GPS History & Trajectory Check**: Suriin ang kasaysayan ng biyahe sa Vectras o Cartrack portal sa eksaktong petsa at oras ng violation (consecutive timestamps o latitude delta: decreasing = SB patungong Manila, increasing = NB patungong probinsya).
2. **Universal Origin/Destination Rule**: Kapag ang galaw ng bus ay patungo sa probinsya o nanggaling sa Cubao / Manila papuntang norte, awtomatikong itala bilang **`NB`**. Kapag pabalik sa Metro Manila terminals, itala bilang **`SB`**.
3. **Standardized Entry**: Eksaktong **`NB`** o **`SB`** uppercase lamang.

---

## 5. Mandatory Sorting & Final Calibration

1. **Mandatory 4-Level Ascending Sort**:
   - **Priority 1**: `Date` (Ascending: Oldest to Newest)
   - **Priority 2**: `Route` (Ascending: A to Z)
   - **Priority 3**: `Bus No.` (Ascending: 0 to 9)
   - **Priority 4**: `Time` (Ascending: Earliest to Latest)
2. **Sequential Re-Numbering of Column A**: Re-number Column A (`1` to `N`) sequentially with zero gaps.
3. **Strict No-Borders Formatting**: **DO NOT ADD BORDERS** to data cells (leave cell borders empty/default). Use Calibri/Arial font (9–11pt), text left/center aligned, Date/Time/Bus No./NB-SB centered.

---

## 6. Daily Operational Checklist for Axcel (Five Star Dedicated)

| Check Item | Validation Rule |
| :--- | :--- |
| **Five Star Fleet Scope?** | Operating strictly within Five Star (`OUT OF ROUTE - FS`) |
| **May Go-Signal Ba?** | Explicit instruction received from Gregor prior to execution |
| **Tama Ba ang Petsang Ginawa?** | Processed strictly the assigned date range |
| **Nasa Tamang Master File Ba?** | Written directly to official `Out of Route Report_[Month].xlsx` |
| **Na-check Ba ang Duplicate?** | Verified target dates were not already present |
| **Lahat Ba ng Units Nakuha sa Vec?** | 100% units flattened without exemptions |
| **Nasalang Ba ang Route Exemptions?** | Excluded Dingalan/Pangatian, Pantabangan/Baluga, San Jose/Talavera & Sto. Niño (Addendum 11/13/2026) |
| **Nahanap Ba ang Lahat ng OOR sa Car?** | Scanned entire sheet including high-row geofences |
| **Geofence Lang Ba sa Cartrack?** | Verified Cartrack has no Address/Position (8 columns only: Col G is `NB / SB`, Col H is `Remarks`) |
| **Na-classify Ba ang NB / SB?** | Bawat violation may tamang 'NB' (outbound probinsya) o 'SB' (inbound Manila) sa Column G (Cartrack) / Column H (Vectras) |
| **Zone In Ba ang Oras sa Vec?** | Time extracted strictly from `Zone in` |
| **Nagawa Ba ang 4-Level Sort?** | Sorted strictly by `Date` &rarr; `Route` &rarr; `Bus No.` &rarr; `Time` |
| **Sequential Ba ang Column A (#)?** | Unbroken `1..N` numbering |
