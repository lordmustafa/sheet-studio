"""Generates a rich 7-sheet Enterprise Relational Demo Workbook (~274 rows)
designed to showcase Smart Lookup (XLOOKUP/Join), Filter-to-Sheet, Bank Reconciliation (Diff),
Conditional Rollups (SUMIFS/COUNTIFS), Cleaning, Analytics, Pivot Tables, and Charts.
"""

from __future__ import annotations

import io
import openpyxl


def build_sample_sheets_data() -> list[dict[str, object]]:
    """Return deterministic 7-sheet relational dataset used by backend & static browser mode."""

    # 1) العملاء (Customers CRM — 25 rows)
    cust_cols = [
        "رمز العميل",
        "اسم العميل",
        "المدينة",
        "القطاع",
        "تصنيف العميل",
        "مسؤول الحساب",
        "رقم الهاتف",
        "الحد الائتماني",
    ]
    cities = ["بغداد", "أربيل", "البصرة", "النجف", "الموصل", "كربلاء", "السليمانية"]
    sectors = ["تجارة عامة", "تقنية معلومات", "مقاولات", "صحة وأدوية", "تجزئة", "تعليم", "صناعة"]
    tiers = ["VIP", "ذهبي", "فضي", "جديد"]
    reps = ["EMP-03", "EMP-08", "EMP-12", "EMP-15", "EMP-19"]
    cust_names = [
        "شركة النور للتجارة العامة", "مؤسسة الأفق التقني", "مجموعة الريادة للمقاولات", "شركة دجلة للحلول الذكية",
        "متجر المستقبل للإلكترونيات", "شركة الفرات للأجهزة", "مجموعة السلام الطبية", "مركز الإبداع الرقمي",
        "شركة الروافد الحديثة", "دار التقنية المتطورة", "مؤسسة البناء الذكي", "شركة الشرق الأوسط للتوزيع",
        "مكتب النخبة للاستشارات", "شركة النخيل التجارية", "أكاديمية الرواد للتعليم", "مستشفى الشفاء التخصصي",
        "شركة القمة للصناعات", "مؤسسة بابل للتجهيزات", "شركة آشور للاتصالات", "مجمع المنصور التجاري",
        "شركة سومر للبرمجيات", "مؤسسة الزوراء الهندسية", "شركة الحدباء للتسويق", "مركز كربلاء الطبي",
        "شركة السندباد للاستيراد",
    ]
    cust_rows = []
    for i, cname in enumerate(cust_names, start=1):
        code = f"CUST-{i:02d}"
        city = cities[(i - 1) % len(cities)]
        sector = sectors[(i - 1) % len(sectors)]
        tier = tiers[0 if i % 6 == 1 else (1 if i % 3 == 0 else (2 if i % 2 == 0 else 3))]
        rep = reps[(i - 1) % len(reps)]
        phone = f"0770{100 + i:03d}{2000 + i * 17:04d}"
        credit = 25000 if tier == "VIP" else (15000 if tier == "ذهبي" else (8000 if tier == "فضي" else 4000))
        cust_rows.append([code, cname, city, sector, tier, rep, phone, credit])

    # 2) المنتجات والمخزون (Products & Inventory — 24 rows)
    prod_cols = [
        "رمز المنتج",
        "اسم المنتج",
        "الفئة",
        "العلامة التجارية",
        "المخزن",
        "الكمية المتوفرة",
        "حد إعادة الطلب",
        "سعر التكلفة",
        "سعر البيع",
        "حالة المخزون",
    ]
    raw_prods = [
        ("لابتوب ThinkPad X1 Carbon", "أجهزة حاسوب", "Lenovo", "مخزن بغداد", 22, 6, 980, 1250),
        ("لابتوب Dell XPS 15", "أجهزة حاسوب", "Dell", "مخزن بغداد", 14, 5, 1050, 1340),
        ("لابتوب MacBook Air M3", "أجهزة حاسوب", "Apple", "مخزن أربيل", 9, 5, 940, 1190),
        ("لابتوب HP EliteBook 840", "أجهزة حاسوب", "HP", "مخزن البصرة", 4, 6, 760, 960),
        ("حاسوب مكتبي OptiPlex 7010", "أجهزة حاسوب", "Dell", "مخزن بغداد", 19, 5, 540, 710),
        ("شاشة LG UltraFine 27 4K", "شاشات", "LG", "مخزن أربيل", 31, 8, 210, 290),
        ("شاشة Dell UltraSharp 27", "شاشات", "Dell", "مخزن بغداد", 18, 6, 260, 350),
        ("شاشة Samsung Smart M8", "شاشات", "Samsung", "مخزن البصرة", 5, 8, 290, 390),
        ("شاشة ASUS ProArt 24", "شاشات", "ASUS", "مخزن أربيل", 15, 5, 195, 265),
        ("طابعة HP LaserJet Pro M404", "طابعات", "HP", "مخزن بغداد", 12, 4, 220, 310),
        ("طابعة Canon imageCLASS", "طابعات", "Canon", "مخزن النجف", 3, 5, 250, 345),
        ("طابعة Epson EcoTank L3250", "طابعات", "Epson", "مخزن البصرة", 20, 6, 155, 225),
        ("ماسح ضوئي Fujitsu ScanSnap", "طابعات", "Fujitsu", "مخزن بغداد", 8, 3, 310, 420),
        ("راوتر MikroTik CCR2004", "شبكات", "MikroTik", "مخزن بغداد", 16, 5, 340, 460),
        ("سويتش Cisco Catalyst 24P", "شبكات", "Cisco", "مخزن أربيل", 7, 4, 410, 550),
        ("نقطة وصول UniFi U6 Pro", "شبكات", "Ubiquiti", "مخزن بغداد", 38, 10, 115, 165),
        ("جدار ناري FortiGate 60F", "شبكات", "Fortinet", "مخزن البصرة", 2, 4, 480, 650),
        ("خادم Dell PowerEdge T350", "سيرفرات", "Dell", "مخزن بغداد", 5, 2, 1650, 2150),
        ("وحدة تخزين Synology NAS 4-Bay", "سيرفرات", "Synology", "مخزن أربيل", 9, 3, 490, 660),
        ("مزود طاقة APC Smart-UPS 1500VA", "طاقة وحماية", "APC", "مخزن بغداد", 14, 5, 320, 430),
        ("ماوس لاسلكي Logitech MX Master 3S", "ملحقات", "Logitech", "مخزن بغداد", 55, 15, 68, 99),
        ("لوحة مفاتيح Keychron K8 Pro", "ملحقات", "Keychron", "مخزن أربيل", 34, 10, 72, 110),
        ("سماعة مؤتمرات Jabra Speak 750", "ملحقات", "Jabra", "مخزن بغداد", 0, 5, 180, 250),
        ("حقيبة لابتوب Samsonite Pro", "ملحقات", "Samsonite", "مخزن البصرة", 44, 12, 45, 75),
    ]
    prod_rows = []
    for idx, (pname, cat, brand, wh, qty, reorder, cost, price) in enumerate(raw_prods, start=101):
        pcode = f"PRD-{idx}"
        status = "نفد" if qty == 0 else ("منخفض" if qty <= reorder else "متوفر")
        prod_rows.append([pcode, pname, cat, brand, wh, qty, reorder, cost, price, status])

    # 3) الموظفين والرواتب (Employees & HR — 20 rows)
    emp_cols = [
        "الرقم الوظيفي",
        "الاسم الكامل",
        "القسم",
        "المسمى الوظيفي",
        "الفرع",
        "تاريخ التعيين",
        "الراتب الأساسي",
        "الحوافز",
        "الحالة",
    ]
    raw_emps = [
        ("أحمد كريم الجبوري", "التطوير", "مهندس برمجيات أول", "بغداد", "2021-03-15", 2400, 300, "نشط"),
        ("سارة علي المنصور", "التصميم", "مصممة UI/UX", "بغداد", "2022-06-01", 1850, 200, "نشط"),
        ("مصطفى حسن العزاوي", "المبيعات", "مدير مبيعات إقليمي", "بغداد", "2020-11-10", 2200, 450, "نشط"),
        ("نور الهدى طارق", "المالية", "محاسبة رئيسية", "بغداد", "2019-09-01", 2050, 250, "نشط"),
        ("علي حسين الساعدي", "التطوير", "مطور بايثون", "أربيل", "2022-01-20", 2150, 250, "نشط"),
        ("زينب محمد الدليمي", "الموارد البشرية", "أخصائية موارد بشرية", "بغداد", "2023-02-14", 1500, 150, "نشط"),
        ("عمر خالد الربيعي", "الدعم الفني", "مهندس شبكات", "البصرة", "2021-08-05", 1700, 180, "في إجازة"),
        ("مريم فاضل الشمري", "المبيعات", "مسؤولة مبيعات الشركات", "أربيل", "2023-05-12", 1600, 320, "نشط"),
        ("يوسف عدنان العبيدي", "التطوير", "مهندس بيانات", "بغداد", "2020-04-18", 2550, 350, "نشط"),
        ("هدى سامي الكعبي", "التسويق", "مديرة تسويق رقمي", "بغداد", "2021-10-01", 1950, 220, "نشط"),
        ("حيدر قاسم الموسوي", "المشتريات", "مسؤول سلاسل الإمداد", "البصرة", "2022-03-09", 1750, 190, "نشط"),
        ("زيد طلال الحديثي", "المبيعات", "مندوب مبيعات أول", "البصرة", "2022-07-22", 1550, 290, "نشط"),
        ("رنا وليد العاني", "المالية", "مدققة مالية", "أربيل", "2021-12-01", 1900, 200, "نشط"),
        ("كرار جاسم الفتلاوي", "المخازن", "مشرف مخازن", "بغداد", "2020-06-15", 1450, 140, "نشط"),
        ("آية محمود الزبيدي", "المبيعات", "تنفيذية حسابات VIP", "بغداد", "2023-01-10", 1650, 380, "نشط"),
        ("بلال سعدون التميمي", "الدعم الفني", "أخصائي أمن سيبراني", "أربيل", "2021-05-25", 2300, 280, "نشط"),
        ("تبارك رحيم الخفاجي", "التسويق", "أخصائية محتوى", "النجف", "2024-02-01", 1300, 120, "نشط"),
        ("وسام عبد الله الجنابي", "الإدارة", "مدير عمليات", "بغداد", "2018-04-01", 2900, 500, "نشط"),
        ("دينا مازن الاورفلي", "المبيعات", "مسؤولة مبيعات الشمال", "أربيل", "2022-09-17", 1600, 310, "نشط"),
        ("أمير فلاح الكناني", "المخازن", "أمين مخزن", "البصرة", "2023-08-01", 1250, 100, "في إجازة"),
    ]
    emp_rows = []
    for i, e in enumerate(raw_emps, start=1):
        emp_rows.append([f"EMP-{i:02d}", *e])

    # 4) الطلبات (Orders — 80 relational rows linking Customers + Products + Sales Reps!)
    ord_cols = [
        "رقم الطلب",
        "التاريخ",
        "رمز العميل",
        "رمز المنتج",
        "مندوب المبيعات",
        "المدينة",
        "الكمية",
        "سعر الوحدة",
        "نسبة الخصم %",
        "صافي المبلغ",
        "حالة الطلب",
    ]
    statuses = ["مدفوعة", "مدفوعة", "مدفوعة", "قيد الانتظار", "مدفوعة", "متأخرة", "مدفوعة", "ملغاة"]
    ord_rows = []
    for n in range(1, 81):
        ord_id = f"ORD-{2000 + n}"
        month = ((n - 1) % 6) + 1
        day = ((n * 3) % 27) + 1
        dt = f"2026-{month:02d}-{day:02d}"
        cust = cust_rows[(n * 3 - 1) % len(cust_rows)]
        prod = prod_rows[(n * 5 - 1) % len(prod_rows)]
        rep_id = reps[(n - 1) % len(reps)]
        city = cust[2]
        qty = ((n * 2) % 9) + 1
        unit_price = prod[8]
        disc = 10 if qty >= 7 else (5 if qty >= 4 else 0)
        net = round(qty * unit_price * (1 - disc / 100.0), 2)
        st = statuses[(n - 1) % len(statuses)]
        ord_rows.append([ord_id, dt, cust[0], prod[0], rep_id, city, qty, unit_price, disc, net, st])

    # 5) كشف البنك للمطابقة (Bank Statement — 62 rows with realistic reconciliation diffs!)
    bank_cols = [
        "رقم الطلب",
        "تاريخ التحصيل",
        "المبلغ بالبنك",
        "البنك",
        "رقم المرجع البنكي",
        "ملاحظات البنك",
    ]
    banks = ["مصرف بغداد", "المصرف العراقي للتجارة TBI", "مصرف المنصور", "مصرف أربيل"]
    bank_rows = []
    for idx, o in enumerate(ord_rows):
        if o[10] not in ("مدفوعة", "متأخرة"):
            continue
        ord_id = o[0]
        # Intentionally omit 3 invoices from bank statement so Reconciliation detects "Missing in Bank"!
        if ord_id in ("ORD-2014", "ORD-2037", "ORD-2062"):
            continue
        amt = o[9]
        note = "تحصيل مطابق"
        # Intentionally introduce bank fee / partial payment discrepancies on 4 orders!
        if ord_id == "ORD-2005":
            amt = round(amt - 25, 2)
            note = "استقطاع عمولة حوالة بنكية"
        elif ord_id == "ORD-2021":
            amt = round(amt - 50, 2)
            note = "دفعة ناقصة من العميل"
        elif ord_id == "ORD-2045":
            amt = round(amt + 15, 2)
            note = "فرق سعر صرف"
        elif ord_id == "ORD-2071":
            amt = round(amt - 35, 2)
            note = "عمولة بوابة دفع إلكتروني"

        bank_rows.append([
            ord_id,
            o[1],
            amt,
            banks[idx % len(banks)],
            f"BNK-{91000 + idx}",
            note,
        ])
    # Add 2 unrecorded bank deposits ("Only in Bank"!)
    bank_rows.append(["ORD-2098", "2026-06-27", 1420, "مصرف بغداد", "BNK-91991", "إيداع غير مسجل بالنظام"])
    bank_rows.append(["ORD-2099", "2026-06-28", 890, "المصرف العراقي للتجارة TBI", "BNK-91992", "تحويل مباشر غير مفوتر"])

    # 6) المصروفات التشغيلية (Operating Expenses — 36 rows)
    exp_cols = ["رقم القيد", "التاريخ", "الشهر", "البند", "القسم", "طريقة الدفع", "المبلغ", "الحالة"]
    exp_templates = [
        ("إيجار المقر الرئيسي والفروع", "الإدارة", "تحويل بنكي", 3800),
        ("تراخيص سحابية Microsoft 365 & AWS", "التطوير", "بطاقة ائتمان", 790),
        ("حملات إعلانية ممولة", "التسويق", "بطاقة ائتمان", 1450),
        ("شحن ونقل بضائع للمحافظات", "المبيعات", "نقدي", 620),
        ("صيانة أجهزة وسيرفرات", "الدعم الفني", "نقدي", 430),
        ("تدريب وتطوير الكوادر", "الموارد البشرية", "تحويل بنكي", 850),
    ]
    exp_rows = []
    q_num = 1
    for m in range(1, 7):
        m_str = f"2026-{m:02d}"
        for t_idx, (item_name, dept, pay_method, base_amt) in enumerate(exp_templates, start=1):
            variance = ((m * 37 + t_idx * 19) % 160) - 60
            amt = max(150, base_amt + variance)
            status = "معتمد" if (q_num % 7 != 0) else "قيد المراجعة"
            exp_rows.append([
                f"EXP-{500 + q_num}",
                f"{m_str}-{(t_idx * 4):02d}",
                m_str,
                item_name,
                dept,
                pay_method,
                amt,
                status,
            ])
            q_num += 1

    # 7) الأهداف الشهرية (Monthly Targets — 18 rows: 6 months × 3 main branches)
    tgt_cols = ["الشهر", "الفرع", "المبيعات المستهدفة", "المبيعات الفعلية", "المصروفات", "نسبة الإنجاز %", "التقييم"]
    tgt_rows = []
    branches = [("بغداد", 28000), ("أربيل", 19000), ("البصرة", 16000)]
    for m in range(1, 7):
        m_str = f"2026-{m:02d}"
        for b_idx, (br, target) in enumerate(branches):
            factor = 0.88 + ((m * 7 + b_idx * 5) % 30) / 100.0
            actual = round(target * factor)
            exp = round(target * 0.24)
            pct = round((actual / target) * 100, 1)
            rating = "ممتاز" if pct >= 100 else ("جيد جداً" if pct >= 90 else "يحتاج متابعة")
            tgt_rows.append([m_str, br, target, actual, exp, pct, rating])

    return [
        {"name": "الطلبات", "columns": ord_cols, "rows": ord_rows},
        {"name": "العملاء", "columns": cust_cols, "rows": cust_rows},
        {"name": "المنتجات والمخزون", "columns": prod_cols, "rows": prod_rows},
        {"name": "كشف البنك للمطابقة", "columns": bank_cols, "rows": bank_rows},
        {"name": "الموظفين والرواتب", "columns": emp_cols, "rows": emp_rows},
        {"name": "المصروفات التشغيلية", "columns": exp_cols, "rows": exp_rows},
        {"name": "الأهداف الشهرية", "columns": tgt_cols, "rows": tgt_rows},
    ]


def generate_sample_workbook_bytes() -> bytes:
    """Create the 7-sheet enterprise demo workbook as .xlsx bytes."""
    wb = openpyxl.Workbook()
    sheets = build_sample_sheets_data()
    for idx, sh in enumerate(sheets):
        ws = wb.active if idx == 0 else wb.create_sheet(str(sh["name"]))
        ws.title = str(sh["name"])
        ws.views.sheetView[0].rightToLeft = True
        ws.append(list(sh["columns"]))  # type: ignore[arg-type]
        for r in sh["rows"]:  # type: ignore[attr-defined]
            ws.append(list(r))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
