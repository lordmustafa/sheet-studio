<div align="center">

<img src="frontend/assets/og-banner.png" alt="SheetStudio — Turn Any Microsoft Excel Workbook Into a Multi-Sheet Operations Studio" width="100%" />

# SheetStudio — استوديو شيتات مايكروسوفت إكسل

**Turn any Microsoft Excel link or workbook into a full multi-sheet CRUD, Analytics, Pivot & Charts Studio — on the Web, Desktop (macOS & Windows), or natively INSIDE Microsoft Excel itself (`Office.js`). Zero coding required.**

**حوّل أي رابط أو ملف Microsoft Excel إلى نظام عمليات متكامل يقرأ كل الشيتات تلقائياً وينشئ صفحة مستقلة لكل شيت — يعمل بدون أي كود في المتصفح، أو على سطح المكتب (Mac & Windows)، أو كإضافة رسمية داخل برنامج Excel نفسه!**

[![License: MIT](https://img.shields.io/badge/License-MIT-10b981.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Web-3b82f6.svg)](#zero-code-quick-start--الاستخدام-بدون-أي-كود)
[![Excel Add-in](https://img.shields.io/badge/Microsoft%20Excel-Native%20Office%20Add--in-059669.svg)](#2-inside-microsoft-excel-zero-install-add-in--داخل-برنامج-إكسل-نفسه)
[![Python](https://img.shields.io/badge/Python-3.10%2B%20%7C%20FastAPI-8b5cf6.svg)](requirements.txt)
[![Bilingual](https://img.shields.io/badge/UI-Arabic%20RTL%20%26%20English%20LTR-f59e0b.svg)](#features--المميزات)

[**🚀 Live Zero-Install Web Studio**](https://lordmustafa.github.io/sheet-studio/) · [**🧩 Download Ready Excel Add-in (`manifest.xml`)**](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml) · [**📖 الدليل بالعربية بالأسفل**](#-الدليل-السريع-بالعربية-بدون-أي-كود)

</div>

---

## Why SheetStudio?

Managing multi-sheet Excel workbooks across **OneDrive**, **SharePoint**, and local `.xlsx` files shouldn't require writing scripts or wrestling with clunky spreadsheets. **SheetStudio** reads **every worksheet automatically** and gives each sheet its own dedicated interactive workspace:

| Capability | Web / Desktop Studio | Native Inside-Excel Add-in (`Office.js`) |
| :--- | :---: | :---: |
| **Auto-Read All Worksheets** (Smart header, type & sample-value detection) | ✅ | ✅ (Live active workbook sync) |
| **Dedicated Page Per Sheet** + Workbook Overview Dashboard | ✅ | ✅ (Follows active Excel sheet) |
| **Full CRUD** (Add, Inline Double-Click Edit, Duplicate, Bulk Delete) | ✅ | ✅ (Writes directly to Excel cells!) |
| **Focused Smart Tools Studio** (Categorized Tool Rail + Step-by-Step Workspace + Quick-Pick Sample Chips) | ✅ (8 No-Formula Tools) | ✅ (Lookup Wizard) |
| **Smart Cross-Sheet Lookup (`XLOOKUP / VLOOKUP`)** with First/Last match & live key samples | ✅ | ✅ (Generates merged Excel sheet!) |
| **Smart Multi-Rule `FILTER` to New Sheet** (`AND/OR`, `between`, `in_list`, column picker & sort) | ✅ | ✅ |
| **Cross-Sheet Reconciliation (`Compare & Diff`)** with numeric `Tolerance` & `Δ` report | ✅ | ✅ |
| **Conditional Cross-Sheet Rollup (`SUMIFS / COUNTIFS`)** with optional filter condition | ✅ | ✅ |
| **Append / Stack Multiple Sheets** (`Power Query Append` — Union/Intersection + Source Sheet column) | ✅ | — |
| **Split Sheet by Category** (`Auto VBA Split` — 1 click creates one sheet per branch/city/status) | ✅ | — |
| **Visual Conditional Rules (`Nested IF / IFS Builder`)** — ordered priority tags without formulas | ✅ | — |
| **Split & Combine Columns (`TEXTSPLIT / CONCAT`)** with instant live Row-1 preview | ✅ | — |
| **8 Ready Zero-Data Excel Templates** (Expenses, Sales CRM, Inventory, HR, Projects, Clinic, Real Estate, Education) | ✅ (+ 1-click `.xlsx` download) | ✅ (Creates blank sheets in Excel!) |
| **Jump to Row in Excel** (`↗` highlight exact row) | — | ✅ |
| **Computed Formula Columns** (`[Qty] * [Unit Price]`) | ✅ | ✅ (Writes native `=F2*G2` formulas!) |
| **Advanced Multi-Condition Filters, Search & Smart Sort** | ✅ | ✅ |
| **Data Cleaning** (Find & Replace, Deduplicate, Trim, Fill Empty) | ✅ | ✅ (Cleans Excel cells live!) |
| **Undo / Redo History** (`Ctrl/Cmd + Z` / `Y`) | ✅ | ✅ |
| **Auto KPIs & Column Profiling** (Completeness, Sum, Avg, Top Values) | ✅ | ✅ (+ Insert Summary Sheet in Excel) |
| **Interactive Pivot / Group-By Tables** | ✅ | ✅ (+ Insert Pivot Sheet in Excel) |
| **Offline HiDPI Charts Studio** (Bar, H-Bar, Line, Donut + PNG) | ✅ | ✅ (+ Insert Native Excel Chart!) |
| **OneDrive / SharePoint Link Loader & MS Graph Private Sync** | ✅ (Desktop Python mode) | Native via Excel |
| **Arabic (`RTL`) + English (`LTR`) + Unified SVG Icons + Dark / Light Themes** | ✅ | ✅ |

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
3. Every worksheet immediately appears in the sidebar with full CRUD, Smart Tools Studio, filters, formulas, KPIs, pivot tables, charts, and 1-click `.xlsx` / `.csv` / `.json` export!

### 2. Inside Microsoft Excel (Zero-Install Add-in) — داخل برنامج إكسل نفسه
Run SheetStudio as an official side-panel (**Taskpane**) right inside **Microsoft Excel** on **macOS**, **Windows**, or **Excel Online** — **no Python or local server needed**:
1. Right-click & save **[`SheetStudio_Cloud_Manifest.xml`](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml)**.
2. Open any workbook in **Excel Online** (or Excel Desktop -> **Home / Insert -> Add-ins -> More Add-ins -> My Add-ins**).
3. Click **Upload My Add-in**, select the downloaded `SheetStudio_Cloud_Manifest.xml`, and click **Upload** — **SheetStudio Studio** opens right inside Excel!

### 3. Full Local Desktop Mode (OneDrive / SharePoint Links & Private MS Graph Sync)
If you want server-side fetching of **OneDrive (`1drv.ms`)** & **SharePoint (`*.sharepoint.com`)** links and **Microsoft Graph** private workbook sync:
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

صُمّم **SheetStudio** بواجهة هادئة ومرتبة وبأولوية واضحة للأزرار ليعمل بسهولة تامة لأي مستخدم بدون أي خبرة برمجية:

1. **الاستخدام الفوري من المتصفح (بدون تحميل أي برنامج):**
   - افتح الرابط المباشر **[https://lordmustafa.github.io/sheet-studio/](https://lordmustafa.github.io/sheet-studio/)** واسحب ملف الإكسل من سطح المكتب وأفلته داخل الصفحة، أو ابدأ بأحد **القوالب الفارغة الجاهزة (8 مجالات)** أو **ملف الأعمال التجريبي (7 شيتات)**.
   - لكل شيت صفحة مستقلة تضم التعديل المباشر بالضغط المزدوج، قائمة `أدوات الجدول` المنظمة (التنظيف وإدارة الأعمدة)، المعادلات، الإحصائيات، الجداول المحورية، والرسوم البيانية.
2. **استوديو «الربط والأدوات الذكية» (بديل معادلات وماكرو إكسل المعقدة):**
   - من داخل أي شيت، افتح تبويب **الربط والأدوات الذكية** واختر أداة واحدة من القائمة الجانبية لتظهر لك بخطوات مرقّمة واضحة بدون ازدحام:
     - **الربط الذكي (XLOOKUP):** جلب أعمدة من شيت آخر مع معاينة المفاتيح واختيار أول/آخر مطابقة.
     - **مقارنة ومطابقة شيتين:** كشف النواقص وفروقات المبالغ (`Δ`) مع هامش سماح رقمي (`Tolerance`).
     - **الملخص الشرطي (SUMIFS / COUNTIFS):** جمع أو عدّ السجلات المرتبطة من شيت تفاصيل مع شرط تصفية اختياري.
     - **دمج عدة شيتات عمودياً (Append / Stack):** تكديس شيتات الأشهر أو الفروع في شيت واحد موحّد مع عمود «مصدر الشيت».
     - **استخراج شيت مفلتر (FILTER):** شروط متعددة (`AND/OR`) مع قيم مقترحة قابلة للنقر واختيار الأعمدة والترتيب.
     - **توزيع الشيت إلى عدة شيتات (Split Sheet):** إنشاء شيت مستقل تلقائياً لكل مدينة أو فرع أو حالة مع معاينة مسبقة.
     - **التصنيف الشرطي الذكي (IF / IFS):** قواعد مرتبة حسب الأولوية لتوليد عمود تصنيف/أولوية تلقائياً بدون معادلات متداخلة.
     - **تقسيم ودمج الأعمدة (Split / Combine):** تفكيك أو دمج النصوص مع معاينة حية فورية للصف الأول.
3. **التشغيل داخل برنامج Microsoft Excel نفسه (بدون بايثون ولا سيرفر!):**
   - حمّل ملف الإضافة الجاهز **[`SheetStudio_Cloud_Manifest.xml`](https://lordmustafa.github.io/sheet-studio/SheetStudio_Cloud_Manifest.xml)**.
   - افتح برنامج **Excel** (أو Excel Online) واذهب إلى: **Insert / Home → Add-ins → My Add-ins → Upload My Add-in** وارفع الملف، لتفتح اللوحة الجانبية داخل إكسل وتعدّل خلاياك وشيتاتك لحظياً!
4. **التشغيل المحلي الكامل على Mac و Windows (لدعم روابط OneDrive و SharePoint الخاصة):**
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
│   ├── workbook_store.py         # Multi-sheet CRUD, 8 Smart Excel Tools, AST formulas, analytics, pivot & XLSX export
│   ├── templates_catalog.py      # 8 bilingual (AR/EN) zero-data multi-sheet Excel templates
│   ├── ms_graph.py               # Optional Microsoft Graph Device-Code & Bearer auth + cloud push
│   ├── certs.py                  # Auto-generated SAN localhost HTTPS certificates for Excel Add-in
│   └── sample_workbook.py        # 7-sheet enterprise relational demo workbook generator
├── frontend/
│   ├── index.html                # Full Web/Desktop Studio (SEO, OpenGraph, JSON-LD, PWA, Drag & Drop)
│   ├── addin.html                # Microsoft Excel Taskpane Add-in UI (Office.js)
│   └── js/
│       ├── app.js                # Studio SPA controller, unified SVG icons & focused Smart Tools workspace
│       ├── office_adapter.js     # Live Office.js (Excel.run) read/write/chart engine
│       ├── browser_engine.js     # Zero-install client-side engine (full parity with backend Smart Tools)
│       ├── charts.js             # Zero-dependency HiDPI Canvas chart renderer (Bar, H-Bar, Line, Donut)
│       └── i18n.js               # Instant Arabic (RTL) & English (LTR) dictionary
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
