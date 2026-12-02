<div align="center">

<img src="frontend/assets/og-banner.png" alt="SheetStudio — Turn Any Microsoft Excel Workbook Into a Multi-Sheet Operations Studio" width="100%" />

# SheetStudio v2 — استوديو شيتات مايكروسوفت إكسل

**Turn any Microsoft Excel link or workbook into a full multi-sheet CRUD, Interactive Smart Dashboards, Cross-Sheet Analytics, Column Format Studio, Pivot & 12-Chart Operations Studio — on the Web, Desktop (macOS & Windows), or natively INSIDE Microsoft Excel itself (`Office.js`). Zero coding required.**

**حوّل أي رابط أو ملف Microsoft Excel إلى نظام عمليات وتحليل متكامل يقرأ كل الشيتات تلقائياً وينشئ صفحة مستقلة وداشبورد تفاعلي لكل شيت بالإضافة لإحصائيات شاملة بين الشيتات وتنسيق احترافي للأعمدة — يعمل بدون أي كود في المتصفح، أو على سطح المكتب (Mac & Windows)، أو كإضافة رسمية داخل برنامج Excel نفسه!**

[![License: MIT](https://img.shields.io/badge/License-MIT-10b981.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Web-3b82f6.svg)](#zero-code-quick-start--الاستخدام-بدون-أي-كود)
[![Excel Add-in](https://img.shields.io/badge/Microsoft%20Excel-Native%20Office%20Add--in-059669.svg)](#2-inside-microsoft-excel-zero-install-add-in--داخل-برنامج-إكسل-نفسه)
[![Python](https://img.shields.io/badge/Python-3.10%2B%20%7C%20FastAPI-8b5cf6.svg)](requirements.txt)
[![Bilingual](https://img.shields.io/badge/UI-Arabic%20RTL%20%26%20English%20LTR-f59e0b.svg)](#why-sheetstudio)

[**🚀 Live Zero-Install Web Studio**](https://lordmustafa.github.io/sheet-studio/) · [**🧩 Download Ready Excel Add-in (`manifest.xml`)**](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml) · [**📖 الدليل بالعربية بالأسفل**](#-الدليل-السريع-بالعربية-بدون-أي-كود)

</div>

---

## Why SheetStudio?

Managing multi-sheet Excel workbooks across **OneDrive**, **SharePoint**, and local `.xlsx` files shouldn't require writing scripts, complex formulas, or wrestling with clunky spreadsheets. **SheetStudio v2** reads **every worksheet automatically** and gives both the workbook and every sheet an interactive operations & analytics workspace:

| Capability | Web / Desktop Studio | Native Inside-Excel Add-in (`Office.js`) |
| :--- | :---: | :---: |
| **Auto-Read All Worksheets** (Smart header, type & sample-value detection) | ✅ | ✅ (Live active workbook sync) |
| **Dedicated Page Per Sheet** + Workbook Overview Dashboard | ✅ | ✅ (Follows active Excel sheet) |
| **Full CRUD** (Add, Inline Double-Click Edit, Duplicate, Bulk Delete) | ✅ | ✅ (Writes directly to Excel cells!) |
| **Smart Single-Sheet Dashboard** (Live slicers, click-to-cross-filter, ranked KPIs, insights & multi-chart grid) | ✅ | — |
| **Save Dashboard as Sheet** (Generates structured worksheet + native embedded Excel charts on `.xlsx` export!) | ✅ | — |
| **Cross-Sheet Statistics & Analytics** (0–100 Health Score gauge, auto-detected relationships, orphan alerts & custom metric comparator) | ✅ | — |
| **Column Format & Data Type Studio** (8 types, currency presets, live Before→After preview & Excel number formats) | ✅ | — |
| **Focused Smart Tools Studio** (8 Zero-Formula Power Tools: Lookup, Reconcile, Rollup, Append, Filter-to-Sheet, Split Sheet, Conditional Rules, Split/Combine) | ✅ (All 8 Tools) | ✅ (Smart Lookup Wizard) |
| **8 Ready Zero-Data Excel Templates** (Expenses, Sales CRM, Inventory, HR, Projects, Clinic, Real Estate, Education) | ✅ (+ 1-click `.xlsx` download) | ✅ (Creates blank sheets in Excel!) |
| **Jump to Row in Excel** (`↗` highlight exact row) | — | ✅ |
| **Computed Formula Columns** (`[Qty] * [Unit Price]`) | ✅ | ✅ (Writes native `=F2*G2` formulas!) |
| **Advanced Multi-Condition Filters, Search & Smart Sort** | ✅ | ✅ |
| **Data Cleaning** (Find & Replace w/ Match Case, Deduplicate by Columns, Trim, Fill Empty) | ✅ | ✅ (Cleans Excel cells live!) |
| **Undo / Redo History** (`Ctrl/Cmd + Z` / `Y`) | ✅ | Native Excel Undo |
| **Auto KPIs & Column Profiling** (Completeness, Sum, Avg, Median, Min/Max, Top Values) | ✅ | ✅ (+ Insert Summary Sheet in Excel) |
| **Interactive Pivot / Group-By Tables** | ✅ | ✅ (+ Insert Pivot Sheet in Excel) |
| **Offline HiDPI Charts Studio** (12 Chart Types: Bar, H-Bar, Line, Area, Donut, Pie, Scatter, Stacked, Grouped, Histogram, Funnel, Radar + PNG) | ✅ (All 12 Types) | ✅ (Bar, H-Bar, Line, Donut + Insert Native Excel Chart!) |
| **OneDrive / SharePoint Link Loader & MS Graph Private Sync** | ✅ (Desktop Python mode) | Native via Excel |
| **Arabic (`RTL`) + English (`LTR`) + Unified SVG Icons + Dark / Light Themes** | ✅ | ✅ |

---

## What's New in SheetStudio v2

### 1. Smart Single-Sheet Interactive Dashboard (`الداشبورد الذكي`)
Every sheet page now includes a dedicated **Smart Dashboard** tab:
- **Live Interactive Slicers**: Instant search, clickable multi-select category pills with live cross-filtered counts, date range (`from` / `to`), numeric range (`min` / `max`), active filter chips, and 1-click **Sync Table Filters**.
- **Ranked KPI Cards & Auto-Insights**: Dynamically recalculate on every filter change; clicking an insight with a filter hint applies it immediately.
- **Interactive Multi-Chart Grid**: Auto-generates 4 diverse smart widgets on first open, lets you add/remove widgets, customize chart type (all **12 chart types**), X/Y/Series axes, and aggregation inline, export crisp HiDPI PNGs, and **click any bar, slice, or histogram bin to cross-filter the entire dashboard**.
- **Save Dashboard as Sheet**: Persists the live dashboard (KPIs + chart tables + embedded metadata) as a real worksheet in your workbook — and exporting to `.xlsx` automatically renders **native embedded Excel charts** (`openpyxl.chart`)!

### 2. Cross-Sheet Statistics & Analytics (`إحصائيات بين الشيتات`)
Accessible from both the sidebar and the Overview header:
- **Workbook Health Score (0–100)**: Visual circular gauge with 6-dimension quality breakdown (Completeness, Type Consistency, Uniqueness, Key Integrity, Header Quality, Outlier Stability) and switchable overview visuals including a **Health Radar** chart.
- **Auto-Detected Relationships & Shared Keys**: Discovers foreign-key bridges (`From Sheet.Col ⇄ To Sheet.Col`), overlap %, cardinality (`N:1`, `1:1`), confidence score, and orphan key warnings — with **1-click jump buttons** directly into **Smart Lookup** or **Compare & Reconcile** pre-filled with the detected keys!
- **Side-by-Side Sheets Comparison & Custom Metric Comparator**: Compare rows, completeness, duplicates, and primary metric stats (`Sum`, `Avg`, `Median`, `Min/Max`) across all sheets, or pick custom metrics across any sheets and compare them in Bar, H-Bar, Donut, Pie, Funnel, or Radar charts (+ PNG export & Save Dashboard as Sheet).

### 3. Column Format & Data Type Studio (`تعديل نوع وتنسيق العمود`)
Click the type badge right inside any Data Table column header (or inside **Manage Columns**):
- **8 Data Types**: `Text`, `Number`, `Integer`, `Currency` (presets: `$`, `د.ع`, `ر.س`, `€`, `د.إ`, `£` + custom symbol & prefix/suffix position), `Percentage` (`auto` / `fraction` / `whole` scale), `Date`, `DateTime`, and `Boolean` (`Yes/No`, `True/False`, `✓/✗`).
- **Fine-Grained Controls**: Decimal places (`0–6`), thousands separator toggle, negative style (`-1,234` vs `(1,234)`), custom prefix/suffix, optional value conversion with error policy (`keep` / `blank` / `default`).
- **Live Before → After Preview**: Shows convertible vs. failed row counts, Excel number format code (e.g. `"$"#,##0.00`), and sample rows before applying — and formatted values display consistently across the Data Table, footer totals, Analytics KPIs, and XLSX export!

---

## Smart Tools Studio — استوديو أدوات الربط والأتمتة الذكية (بدون معادلات!)

Inside every sheet page, the **Smart Tools** tab provides a clean **Tool Rail + Focused Step-by-Step Workspace** (one tool at a time, zero clutter) with live sample-value previews and clickable quick-pick chips. Every tool works identically in both the local Python server and zero-install browser mode:

| Tool | Excel Equivalent | What It Does |
| :--- | :--- | :--- |
| **Smart Lookup** (الربط الذكي) | `XLOOKUP / VLOOKUP` | Match keys across sheets with live sample key preview, choose First/Last match, pull any number of columns into a new merged sheet or in-place. |
| **Compare & Reconcile** (مقارنة ومطابقة شيتين) | Reconciliation / Diff | Compare two sheets (e.g., Orders vs. Bank Statement), detect missing records & exact differences (`Δ`), with optional numeric tolerance (`Tolerance`). |
| **Conditional Rollup** (الملخص الشرطي) | `SUMIFS / COUNTIFS / AVERAGEIFS` | Sum, count, average, min, or max related rows from a detail sheet with an optional filter condition (e.g., `Status = Paid`). |
| **Append / Stack Sheets** (دمج عدة شيتات عمودياً) | `Power Query Append` | Stack 2+ sheets (months, branches) into one unified master sheet with Union/Intersection column alignment and automatic `Source Sheet` tagging. |
| **Extract Filtered Sheet** (استخراج شيت مفلتر) | `FILTER + SORT` | Combine multiple `AND/OR` conditions with quick-pick value chips, choose output columns, sort ascending/descending, and export to a standalone sheet. |
| **Split Sheet by Category** (توزيع الشيت لعدة شيتات) | `VBA Split Macro` | Turn one master sheet into separate sheets (one per unique city, branch, or status) in one click, with a live preview of sheet names before running. |
| **Conditional Rules** (التصنيف الشرطي الذكي) | `Nested IF / IFS` | Build ordered priority rules visually (e.g., `Amount ≥ 5000 → VIP`, `Status = Late → Urgent`, else `Standard`) without writing nested formulas. |
| **Split & Combine Columns** (تقسيم ودمج الأعمدة) | `TEXTSPLIT / CONCAT` | Split text by delimiter or merge multiple columns with an instant live Row-1 preview as you type. |

---

## Zero-Code Quick Start — الاستخدام بدون أي كود

SheetStudio is designed so **anyone** (accountants, operations managers, business owners, analysts) can use it immediately **without touching code or terminal commands**:

### 1. Instant Browser Studio (Zero Install!)
1. Open **[https://lordmustafa.github.io/sheet-studio/](https://lordmustafa.github.io/sheet-studio/)** in Chrome, Edge, or Safari (you can even click **"Install App"** in your browser's address bar to pin it to your Windows Taskbar or Mac Dock!).
2. **Drag and drop** any `.xlsx`, `.xlsm`, `.xls`, or `.csv` file anywhere on the window — or click **"Try Enterprise Demo Workbook (7 Sheets • 260+ Rows)"** or pick one of the **8 Blank Templates**.
3. Every worksheet immediately appears in the sidebar with full CRUD, Smart Interactive Dashboard, Cross-Sheet Analytics, Column Format Studio, Smart Tools, filters, formulas, KPIs, pivot tables, 12 chart types, and 1-click `.xlsx` / `.csv` / `.json` export!

### 2. Inside Microsoft Excel (Zero-Install Add-in) — داخل برنامج إكسل نفسه
Run SheetStudio as an official side-panel (**Taskpane**) right inside **Microsoft Excel** on **macOS**, **Windows**, or **Excel Online** — **no Python or local server needed**:
1. Right-click & save **[`SheetStudio_Cloud_Manifest.xml`](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml)**.
2. Open any workbook in **Excel Online** (or Excel Desktop -> **Home / Insert -> Add-ins -> More Add-ins -> My Add-ins**).
3. Click **Upload My Add-in**, select the downloaded `SheetStudio_Cloud_Manifest.xml`, and click **Upload** — **SheetStudio** opens right inside Excel!

### 3. Full Local Desktop Mode (OneDrive / SharePoint Links & Private MS Graph Sync)
If you want server-side fetching of **OneDrive (`1drv.ms`)** & **SharePoint (`*.sharepoint.com`)** links, **Microsoft Graph** private workbook sync, and **native embedded Excel charts on Dashboard `.xlsx` export**:
- **macOS:** Double-click `run_mac.command` (or `addin/install_and_run_mac.command` for offline local Excel Add-in).
- **Windows:** Double-click `run_windows.bat` (or `addin/install_and_run_windows.bat` for offline local Excel Add-in).
- Or download prebuilt standalone executables from the **GitHub Actions / Releases** tab.

---

## Screenshots

<p align="center">
  <img src="frontend/assets/screenshot-studio.png" alt="SheetStudio Multi-Sheet Web & Desktop Studio" width="68%" />
  <img src="frontend/assets/screenshot-addin.png" alt="SheetStudio Native Inside-Excel Taskpane Add-in" width="29%" />
</p>

---

## 🇮🇶 الدليل السريع بالعربية (بدون أي كود)

صُمّم **SheetStudio v2** بواجهة هادئة ومرتبة وبأولوية واضحة للأزرار ليعمل بسهولة تامة لأي مستخدم بدون أي خبرة برمجية:

1. **الاستخدام الفوري من المتصفح (بدون تحميل أي برنامج):**
   - افتح الرابط المباشر **[https://lordmustafa.github.io/sheet-studio/](https://lordmustafa.github.io/sheet-studio/)** واسحب ملف الإكسل من سطح المكتب وأفلته داخل الصفحة، أو ابدأ بأحد **القوالب الفارغة الجاهزة (8 مجالات)** أو **ملف الأعمال التجريبي (7 شيتات)**.
   - لكل شيت صفحة مستقلة تضم التعديل المباشر بالضغط المزدوج، **تعديل نوع وتنسيق الأعمدة** بالضغط على شارة النوع في رأس أي عمود (عملة، نسبة مئوية، تاريخ، منطقي مع معاينة حية قبل التطبيق)، المعادلات، التنظيف، الإحصائيات، الجداول المحورية، و **12 نوعاً من الرسوم البيانية**.
2. **الداشبورد الذكي لكل شيت + حفظه كشيت إكسل حقيقي:**
   - افتح تبويب **الداشبورد الذكي** داخل أي شيت لتصفية البيانات لحظياً عبر المقطّعات التفاعلية (Slicers) ونطاق التاريخ والأرقام، واضغط على أي عمود أو شريحة في أي رسم للتصفية المتقاطعة (Cross-Filter) عبر كل الرسوم!
   - اضغط **حفظ الداشبورد كشيت** لإنشاء شيت داشبورد منظم داخل الملف يتضمن رسوماً بيانية أصلية عند التصدير إلى Excel (`.xlsx`).
3. **إحصائيات بين الشيتات (Cross-Sheet Analytics):**
   - افتح **إحصائيات بين الشيتات** من القائمة الجانبية أو من صفحة النظرة العامة لمشاهدة **درجة صحة الملف (0–100)**، واكتشاف العلاقات والمفاتيح المشتركة والسجلات اليتيمة تلقائياً مع أزرار قفز فوري إلى **الربط الذكي** أو **المقارنة والمطابقة**، ومقارنة أي مؤشرات عبر الشيتات.
4. **استوديو «الربط والأدوات الذكية» (8 أدوات بديلة لمعادلات وماكرو إكسل):**
   - **الربط الذكي (XLOOKUP)**، **مقارنة ومطابقة شيتين (Δ & Tolerance)**، **الملخص الشرطي (SUMIFS / COUNTIFS)**، **دمج عدة شيتات عمودياً (Append)**، **استخراج شيت مفلتر (FILTER)**، **توزيع الشيت إلى عدة شيتات (Split Sheet)**، **التصنيف الشرطي الذكي (IF / IFS)**، و **تقسيم ودمج الأعمدة مع معاينة فورية**.
5. **التشغيل داخل برنامج Microsoft Excel نفسه (بدون بايثون ولا سيرفر!):**
   - حمّل ملف الإضافة الجاهز **[`SheetStudio_Cloud_Manifest.xml`](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml)**.
   - افتح برنامج **Excel** (أو Excel Online) واذهب إلى: **Insert / Home → Add-ins → My Add-ins → Upload My Add-in** وارفع الملف، لتفتح اللوحة الجانبية داخل إكسل وتعدّل خلاياك وشيتاتك لحظياً!
6. **التشغيل المحلي الكامل على Mac و Windows (لدعم روابط OneDrive و SharePoint الخاصة):**
   - على **Mac:** اضغط مرتين فقط على `run_mac.command` (أو `addin/install_and_run_mac.command`).
   - على **Windows:** اضغط مرتين فقط على `run_windows.bat` (أو `addin/install_and_run_windows.bat`).

---

## Project Architecture

```text
sheet-studio/
├── app.py                        # Cross-platform localhost HTTP & HTTPS (--addin) launcher
├── backend/
│   ├── main.py                   # FastAPI REST API + static SPA & Office Add-in routes
│   ├── excel_fetcher.py          # OneDrive, SharePoint, MS Graph & Google Sheets link resolver
│   ├── workbook_store.py         # Multi-sheet CRUD, Column Formats, 8 Smart Tools, Analytics, Pivot, Dashboards & XLSX export
│   ├── templates_catalog.py      # 8 bilingual (AR/EN) zero-data multi-sheet Excel templates
│   ├── ms_graph.py               # Optional Microsoft Graph Device-Code & Bearer auth + cloud push
│   ├── certs.py                  # Auto-generated SAN localhost HTTPS certificates for Excel Add-in
│   └── sample_workbook.py        # 7-sheet enterprise relational demo workbook generator
├── frontend/
│   ├── index.html                # Full Web/Desktop Studio (SEO, OpenGraph, JSON-LD, PWA, Drag & Drop)
│   ├── addin.html                # Microsoft Excel Taskpane Add-in UI (Office.js)
│   ├── css/
│   │   ├── styles.css            # Core Dark/Light RTL & LTR theme
│   │   ├── dashboards.css        # Smart Dashboard, Cross-Sheet Analytics & Column Format Studio styles
│   │   └── addin.css             # Compact Excel Taskpane styles
│   └── js/
│       ├── i18n.js               # Instant Arabic (RTL) & English (LTR) dictionary
│       ├── format_utils.js       # 8-type value parser, formatter & Excel numFmt generator
│       ├── charts.js             # Zero-dependency HiDPI Canvas renderer (12 chart types + cross-filter click + PNG)
│       ├── browser_analytics.js  # Client-side Cross-Sheet Analytics, Smart Dashboard & Save-as-Sheet engine
│       ├── browser_engine.js     # Zero-install client-side workbook engine (full parity with backend API)
│       ├── column_format_ui.js   # Interactive Column Data Type & Format Editor modal with live preview
│       ├── cross_analytics_ui.js # Cross-Sheet Statistics, Health Score gauge, Relationships & Metric Comparator UI
│       ├── smart_dashboard_ui.js # Single-Sheet Smart Dashboard with live slicers, cross-filtering & Save-as-Sheet
│       ├── app.js                # Studio SPA controller, unified SVG icons & focused Smart Tools workspace
│       └── office_adapter.js     # Live Office.js (Excel.run) read/write/chart engine
├── addin/
│   ├── manifest.cloud.xml        # Zero-install GitHub Pages Excel Add-in manifest
│   ├── manifest.xml              # Localhost HTTPS Excel Add-in manifest
│   ├── install_and_run_mac.command
│   └── install_and_run_windows.bat
└── tests/
    └── test_app.py               # End-to-end automated unit & integration test suite
```

---

## Developer CLI Usage

```bash
# Install dependencies
pip install -r requirements.txt

# Run Web/Desktop Studio on http://127.0.0.1:8000
python app.py

# Run HTTPS Microsoft Excel Add-in server on https://localhost:8443/addin
python app.py --addin

# Run automated test suite
python -m unittest discover -s tests -v
```

---

## License

Released under the [MIT License](LICENSE).
