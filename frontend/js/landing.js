/**
 * SheetStudio Landing Page — Bilingual switcher (English & Arabic).
 * Zero network calls, zero inline scripts, zero innerHTML.
 */

(function () {
  "use strict";

  const STRINGS = {
    en: {
      page_title: "SheetStudio – Free Microsoft Excel Multi-Sheet Studio for Windows, macOS & Web",
      nav_webapp: "Web Studio",
      nav_features: "Features",
      nav_how: "How to use",
      nav_download: "Download",
      nav_faq: "FAQ",
      nav_github: "GitHub",
      lang_toggle: "العربية",

      hero_title: "Turn any Excel workbook into a multi-sheet operations studio",
      hero_lead:
        "Auto-read every worksheet with smart header detection, full CRUD, visual XLOOKUP & SUMIFS, 12 chart types, smart dashboards, and 8 ready templates — in your browser, on macOS & Windows, or natively inside Microsoft Excel.",
      pill_1: "Free and open source",
      pill_2: "Works offline",
      pill_3: "No ads, no sign-up",
      pill_4: "Native Excel Add-in",
      cta_web: "Use it online (No install)",
      cta_download: "Download desktop app",
      cta_github: "View on GitHub",
      hero_caption: "Drag & drop any .xlsx, .xls or .csv file — every sheet gets its own interactive workspace.",

      feat_title: "Everything a modern Excel workflow needs",
      feat_sub: "One lightweight desktop app, a zero-install Web Studio, and a native inside-Excel Add-in. Zero coding required.",
      f1_t: "Dedicated page per sheet",
      f1_p: "Reads every worksheet automatically with smart header detection, column types, and a workbook overview.",
      f2_t: "Full CRUD & cleaning",
      f2_p: "Add, inline double-click edit, duplicate, bulk delete, find & replace, deduplicate, and full Undo/Redo.",
      f3_t: "Visual Smart Tools",
      f3_p: "No formulas to memorize: visual XLOOKUP, FILTER to sheet, SUMIFS rollup, IF/IFS rules, and reconciliation.",
      f4_t: "Smart Dashboards & 12 Charts",
      f4_p: "Auto-built interactive dashboards with slicers, KPIs, 12 chart types, PNG export, and native Excel charts.",
      f5_t: "Cross-sheet analytics",
      f5_p: "Detects relationships across worksheets, orphan rows, weighted health scores, and cross-sheet summaries.",
      f6_t: "Column formatting studio",
      f6_p: "Format currency, percentages, dates, and booleans with live preview and native Excel number masks.",
      f7_t: "8 ready blank templates",
      f7_p: "Expenses, Sales CRM, Inventory, HR, Projects, Clinic, Real Estate, and Education — ready to edit or export.",
      f8_t: "Inside Microsoft Excel",
      f8_p: "Load the official Office.js Taskpane Add-in inside Excel on macOS, Windows, or Excel Online to edit live cells.",
      f9_t: "100% Private & Bilingual",
      f9_p: "Full Arabic (RTL) and English (LTR) with Dark/Light themes. Your spreadsheets stay local on your device.",

      preview_title: "Web Studio & Native Excel Add-in",
      preview_sub: "Use SheetStudio standalone in your browser or desktop, or docked right beside your cells inside Microsoft Excel.",

      how_title: "How to get started",
      how_sub: "It takes less than a minute — zero setup required.",
      how_1: "Open the Web Studio directly in your browser or download the desktop app for Windows or macOS.",
      how_2: "Drag & drop any .xlsx, .xls or .csv file — or try the 7-sheet demo workbook or 8 ready templates.",
      how_3: "Switch between worksheets in the sidebar to edit cells, clean data, format columns, or run XLOOKUP & SUMIFS.",
      how_4: "Open Smart Dashboards & Charts to build interactive KPIs, pivot tables, and visual reports in one click.",
      how_5: "Export the updated multi-sheet workbook back to .xlsx, .csv, or .json anytime.",
      how_guide_prefix: "Want to run it inside Excel? Download ",
      how_guide_link: "SheetStudio_Cloud_Manifest.xml",

      dl_title: "Direct Download",
      dl_sub: "Free for personal and commercial use. Includes OneDrive/SharePoint link fetcher & Microsoft Graph sync.",
      th_system: "System",
      th_file: "Direct Download",
      th_notes: "First launch",
      os_win: "Windows 10 / 11 (x64)",
      os_mac_arm: "macOS (Apple Silicon)",
      os_excel: "Microsoft Excel Add-in",
      btn_dl_win: "Download .exe",
      btn_dl_mac_arm: "Download .dmg",
      btn_dl_mac_zip: ".zip",
      btn_dl_addin: "Download manifest.xml",
      note_win: "Single file, no Python needed. SmartScreen: More info → Run anyway",
      note_mac: "Drag to Applications. If \"Not Opened\" appears: click Done → System Settings → Privacy & Security → Open Anyway",
      note_excel: "Excel → Add-ins → My Add-ins → Upload My Add-in (no local server)",
      mac_gatekeeper_q: "Seeing \u201c\"SheetStudio\" Not Opened\u201d on macOS? Open it in 10 seconds",
      mac_gatekeeper_a:
        "Because SheetStudio is 100% free and open-source (without a paid Apple App Store certificate), macOS Sequoia shows a one-time Gatekeeper prompt on first launch: (1) Click Done — do NOT click Move to Trash. (2) Open System Settings → Privacy & Security, scroll down to Security, and click Open Anyway next to SheetStudio. After this one-time confirmation, SheetStudio opens normally every time — or click \"Use it online\" above with zero download!",
      dl_all_releases: "View all releases & SHA-256 checksums on GitHub",

      faq_title: "Questions",
      q1: "Is SheetStudio really free?",
      a1: "Yes. It is open source under the MIT license, with no ads, no account required, and no paid plan.",
      q2: "Does the web version upload my Excel files to a server?",
      a2: "Never. In Web Studio mode, your Excel workbooks are parsed, edited, analyzed, and exported 100% locally inside your browser.",
      q3: "When should I download the desktop app for macOS or Windows?",
      a3: "Use the desktop app if you want server-side fetching of OneDrive/SharePoint sharing links, private Microsoft Graph sync, or offline local execution without a browser internet connection.",
      q4: "Can I use SheetStudio directly inside Microsoft Excel?",
      a4: "Yes. Download SheetStudio_Cloud_Manifest.xml and upload it under My Add-ins in Excel Desktop or Excel Online to edit live cells, insert pivots, and add native charts.",
      q5: "Does it support Arabic (RTL) spreadsheets?",
      a5: "Yes. Both the interface and exported .xlsx files fully support Arabic RTL and English LTR, including proper worksheet direction and Unicode text.",

      footer_license: "SheetStudio is free software under the ",
      footer_mit: "MIT License",
      footer_issue: "Report a problem",
      footer_github: "GitHub",
    },
    ar: {
      page_title: "SheetStudio – استوديو شيتات إكسل مجاني لويندوز وماك والويب وإكسل",
      nav_webapp: "نسخة الويب",
      nav_features: "المميزات",
      nav_how: "طريقة الاستخدام",
      nav_download: "التحميل",
      nav_faq: "الأسئلة الشائعة",
      nav_github: "GitHub",
      lang_toggle: "English",

      hero_title: "حوّل أي ملف مايكروسوفت إكسل إلى استوديو عمليات متكامل",
      hero_lead:
        "يقرأ جميع الشيتات تلقائياً مع كشف ذكي للعناوين، وتعديل وحذف وتنظيف شامل، وأدوات XLOOKUP و SUMIFS المرئية، و12 نوعاً من الرسوم البيانية ولوحات التحكم الذكية، و8 قوالب جاهزة — في المتصفح أو على ماك وويندوز أو داخل برنامج Excel نفسه.",
      pill_1: "مجاني ومفتوح المصدر",
      pill_2: "يعمل بدون إنترنت",
      pill_3: "بلا إعلانات ولا تسجيل",
      pill_4: "إضافة أصلية داخل Excel",
      cta_web: "استخدمه أونلاين (بدون تثبيت)",
      cta_download: "تحميل تطبيق الحاسوب",
      cta_github: "المصدر على GitHub",
      hero_caption: "اسحب وأفلت أي ملف .xlsx أو .xls أو .csv — ويحصل كل شيت على مساحة عمل تفاعلية مستقلة.",

      feat_title: "كل ما تحتاجه لإدارة وتحليل ملفات إكسل باحترافية",
      feat_sub: "تطبيق خفيف على جهازك، أو استوديو فوري في المتصفح، أو إضافة رسمية داخل برنامج Excel — بدون أي كود.",
      f1_t: "صفحة مستقلة لكل شيت",
      f1_p: "يقرأ كل صفحات ملف الإكسل تلقائياً مع كشف ذكي لصف العناوين وأنواع الأعمدة ونظرة عامة شاملة.",
      f2_t: "عمليات CRUD وتنظيف شاملة",
      f2_p: "إضافة وتعديل فوري بالضغط المزدوج، تكرار، حذف جماعي، بحث واستبدال، إزالة التكرار، وتراجع Undo/Redo.",
      f3_t: "أدوات ذكية مرئية بدون معادلات",
      f3_p: "معالجات مرئية لـ XLOOKUP و FILTER و SUMIFS وقواعد IF/IFS ومطابقة الفواتير وكشوفات الحسابات.",
      f4_t: "لوحات تحكم ذكية و12 رسم بياني",
      f4_p: "لوحات تحكم تفاعلية تلقائية مع فلاتر Slicers ومؤشرات KPI و12 نوعاً من الرسوم وتصدير PNG وإكسل.",
      f5_t: "إحصائيات مترابطة بين الشيتات",
      f5_p: "يكتشف العلاقات بين الشيتات تلقائياً والصفوف غير المطابقة وجودة البيانات وملخصات الملف بالكامل.",
      f6_t: "استوديو تنسيق الأعمدة",
      f6_p: "نسّق العملات والنسب المئوية والتواريخ والقيم المنطقية مع معاينة فورية وتصدير بأقنعة إكسل الأصلية.",
      f7_t: "8 قوالب إكسل فارغة جاهزة",
      f7_p: "المصاريف، المبيعات، المخزون، الموارد البشرية، المشاريع، العيادات، العقارات، والتعليم — جاهزة فوراً.",
      f8_t: "يعمل داخل Microsoft Excel نفسه",
      f8_p: "ثبّت إضافة Office.js الجانبية داخل إكسل على ماك أو ويندوز أو Excel Online لتعديل الخلايا لحظياً.",
      f9_t: "خصوصية 100% وعربي وإنجليزي",
      f9_p: "واجهة كاملة بالعربية (RTL) والإنجليزية (LTR) مع الوضعين الداكن والفاتح — وبياناتك تبقى على جهازك.",

      preview_title: "استوديو الويب وسطح المكتب + إضافة داخل Excel",
      preview_sub: "استخدم SheetStudio بشكل مستقل في المتصفح أو على حاسوبك، أو كلوحة جانبية مباشرة بجانب خلاياك داخل برنامج Excel.",

      how_title: "كيف تبدأ؟",
      how_sub: "العملية تستغرق أقل من دقيقة — بدون أي إعداد مسبق.",
      how_1: "افتح نسخة الويب مباشرة من المتصفح، أو حمّل تطبيق سطح المكتب لويندوز أو ماك.",
      how_2: "اسحب وأفلت أي ملف .xlsx أو .xls أو .csv — أو جرّب ملف الديمو (7 شيتات) أو القوالب الثمانية الجاهزة.",
      how_3: "تنقّل بين الشيتات من القائمة الجانبية لتعديل الخلايا، تنظيف البيانات، تنسيق الأعمدة، أو تشغيل XLOOKUP و SUMIFS.",
      how_4: "افتح لوحات التحكم الذكية والرسوم البيانية لإنشاء مؤشرات KPI وجداول محورية وتقارير بضغطة واحدة.",
      how_5: "صدّر الملف المحدّث بكل شيتاته بصيغة .xlsx أو .csv أو .json في أي وقت.",
      how_guide_prefix: "تريد تشغيله داخل برنامج Excel نفسه؟ حمّل ملف ",
      how_guide_link: "SheetStudio_Cloud_Manifest.xml",

      dl_title: "التحميل المباشر",
      dl_sub: "مجاني للاستخدام الشخصي والتجاري. يتضمن جلب روابط OneDrive و SharePoint ومزامنة Microsoft Graph.",
      th_system: "النظام",
      th_file: "تحميل مباشر",
      th_notes: "التشغيل الأول",
      os_win: "ويندوز 10 / 11 (x64)",
      os_mac_arm: "ماك (Apple Silicon M1/M2/M3/M4)",
      os_excel: "إضافة Microsoft Excel",
      btn_dl_win: "تحميل .exe",
      btn_dl_mac_arm: "تحميل .dmg",
      btn_dl_mac_zip: ".zip",
      btn_dl_addin: "تحميل manifest.xml",
      note_win: "ملف واحد بدون الحاجة لتثبيت Python. في SmartScreen اختر: More info ← Run anyway",
      note_mac: "اسحبه إلى Applications. عند ظهور نافذة Not Opened لأول مرة: اضغط Done ← ثم System Settings ← Privacy & Security ← Open Anyway",
      note_excel: "من إكسل: Add-ins ← My Add-ins ← Upload My Add-in (بدون سيرفر محلي)",
      mac_gatekeeper_q: "ظهرت لك رسالة «\"SheetStudio\" Not Opened» على الماك؟ الحل الرسمي بـ 10 ثوانٍ",
      mac_gatekeeper_a:
        "لأن البرنامج مجاني ومفتوح المصدر بالكامل (بدون شهادة متجر أبل المدفوعة 99$/سنوياً)، يُظهر نظام macOS Sequoia هذا التنبيه عند التشغيل الأول فقط: (1) اضغط Done (تم) ولا تضغط Move to Trash. (2) افتح إعدادات النظام System Settings ← الخصوصية والأمان Privacy & Security، انزل للأسفل واضغط Open Anyway (فتح على أي حال) بجانب SheetStudio، وسيعمل التطبيق طبيعياً دائماً بعد هذه المرة! كما يمكنك الضغط على «استخدمه أونلاين» بالأعلى لاستخدام الأداة كاملة بالمتصفح فوراً بدون تحميل.",
      dl_all_releases: "عرض جميع الإصدارات وملفات التحقق SHA-256 على GitHub",

      faq_title: "الأسئلة الشائعة",
      q1: "هل SheetStudio مجاني فعلاً؟",
      a1: "نعم، البرنامج مجاني ومفتوح المصدر برخصة MIT بدون إعلانات أو حسابات أو خطط مدفوعة.",
      q2: "هل نسخة الويب ترفع ملفات الإكسل الخاصة بي لأي سيرفر؟",
      a2: "أبداً. في وضع الويب تتم قراءة وتعديل وتحليل وتصدير ملفاتك 100% محلياً داخل متصفحك بدون رفعها لأي خادم.",
      q3: "متى أحتاج لتحميل تطبيق سطح المكتب على ماك أو ويندوز؟",
      a3: "استخدم تطبيق الحاسوب إذا أردت قراءة روابط OneDrive و SharePoint الخاصة أو مزامنة Microsoft Graph أو العمل بالكامل بدون إنترنت.",
      q4: "هل يمكنني استخدام SheetStudio داخل برنامج Microsoft Excel نفسه؟",
      a4: "نعم، حمّل ملف SheetStudio_Cloud_Manifest.xml وارفعه من قسم My Add-ins داخل Excel Desktop أو Excel Online لتعديل الخلايا وإدراج الرسوم مباشرة.",
      q5: "هل يدعم الملفات العربية واتجاه اليمين لليسار (RTL)؟",
      a5: "نعم بالكامل، سواء في الواجهة أو في ملفات .xlsx المُصدّرة مع ضبط اتجاه الصفحات والنصوص العربية بشكل صحيح.",

      footer_license: "SheetStudio برنامج مجاني ومفتوح المصدر برخصة ",
      footer_mit: "MIT License",
      footer_issue: "الإبلاغ عن مشكلة",
      footer_github: "GitHub",
    },
  };

  function detectLang() {
    const q = (new URLSearchParams(window.location.search).get("lang") || "").toLowerCase();
    if (q === "ar" || q === "en") return q;
    return (navigator.language || "en").toLowerCase().startsWith("ar") ? "ar" : "en";
  }

  let currentLang = detectLang();

  function applyLang(lang) {
    currentLang = lang;
    const dict = STRINGS[lang] || STRINGS.en;
    const isAr = lang === "ar";

    document.documentElement.lang = lang;
    document.documentElement.dir = isAr ? "rtl" : "ltr";
    document.title = dict.page_title;

    document.querySelectorAll("[data-i18n]").forEach((el) => {
      const key = el.getAttribute("data-i18n");
      if (dict[key]) el.textContent = dict[key];
    });

    const host = (window.location.hostname || "").toLowerCase();
    const isGithubPages = host.endsWith(".github.io") || window.location.protocol === "file:";
    const baseApp = isGithubPages ? "./index.html" : "./app";
    const appHref = isAr ? `${baseApp}?lang=ar` : `${baseApp}?lang=en`;
    document.querySelectorAll("[data-app-link]").forEach((a) => {
      a.setAttribute("href", appHref);
    });
  }

  document.addEventListener("DOMContentLoaded", () => {
    applyLang(currentLang);
    if (/Mac|iPod|iPhone|iPad/i.test(navigator.platform || navigator.userAgent || "")) {
      const macDetails = document.getElementById("macGatekeeperDetails");
      if (macDetails) macDetails.open = true;
    }
    const btn = document.getElementById("langBtn");
    if (btn) {
      btn.addEventListener("click", () => {
        applyLang(currentLang === "ar" ? "en" : "ar");
      });
    }
  });
})();
