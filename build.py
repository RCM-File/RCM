"""منصة متابعة الأدوية في دورة الإيرادات RCM — الأدوية المكوّدة والأسعار والأدوية الموقوفة.

الجزء الأول: الأدوية الموقوفة. يستخرج الأدوية الموقوفة في كل مستشفى بالاعتماد على تقرير NPHIES (عمود DISCONTINUE_DATE).

المرجع الأساسي: nphies drug report (CODE = GTIN، OTHER_CODES_VALUE = رقم تسجيل SFDA).
المرجع الثانوي: قائمة IDF — للمعلومة فقط (هل الدواء الموقوف ما زال في قائمة IDF).

التصنيف (كل صنف في فئة واحدة فقط):
  نشط                 — Gtin Code موجود في NPHIES بدون تاريخ إيقاف
  موقوف               — Gtin Code موجود في NPHIES بتاريخ إيقاف ≤ اليوم،
                         أو (لا يوجد GTIN مطابق) ورقم التسجيل يطابق أدوية موقوفة فقط في NPHIES
  غير موجود في NPHIES — Gtin Code رقم فعلي لا يوجد في NPHIES (إن وُجد رقم التسجيل نذكر كود NPHIES الصحيح)
  بدون GTIN           — Unlisted / UNMAPPED / كود 999… / قيمة غير صالحة

الإضافات:
  البدائل        — أدوية نشطة في NPHIES بنفس المادة الفعالة والتركيز ومجموعة الشكل الصيدلاني
                   (الممتد المفعول لا يُستبدل بالعادي). الترتيب: متوفر في المستشفى، ثم في IDF، ثم الأرخص.
  تصحيح الأكواد  — أصناف رقم تسجيلها موجود في NPHIES بكود GTIN مختلف → ملف Code_Corrections.xlsx
  المقارنة الشهرية — لقطة لكل تقرير أسعار في history/؛ تُقارن بآخر لقطة سابقة (موقوف جديد / تمت معالجته)
  الإيقاف الحديث — تاريخ الإيقاف خلال آخر RECENT_DAYS يوماً

الجزء الثاني: قائمة الأسعار (مدمجة من RcmFile) — الدالة pricing() وملفاتها في files/pricing/
"""
import json, re, sys, collections, datetime, shutil, hashlib
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
def latest_report():
    """أحدث «Price List Report <يوم-شهر-سنة>.xlsx» في المجلد حسب التاريخ في اسم الملف."""
    def key(f):
        m = re.search(r"(\d{1,2})-(\d{1,2})-(\d{4})", f.name)
        return (int(m[3]), int(m[2]), int(m[1])) if m else (0, 0, 0)
    found = sorted((f for f in HERE.glob("Price List Report*.xlsx") if not f.name.startswith("~$")), key=key)
    if not found: sys.exit("لم يُعثر على ملف Price List Report في المجلد")
    return found[-1]


REPORT = latest_report()
NPHIES_SRC = HERE / "nphies drug report- updated 6th Dec 2026 - 75 drugs highlighted.xlsx"
IDF_SRC = HERE / "IDF_List_2026-12.xlsx"
OUT = HERE / "files"
HISTORY = HERE / "history"
TODAY = datetime.date.today()
NOW = datetime.datetime.now()
RECENT_DAYS = 90
MAX_ALTS = 5

HOSPITALS = {
    "AJYAD EMERGENCY HOSPITAL":               "مستشفى أجياد للطوارئ",
    "Al Noor Specialist Hospital":            "مستشفى النور التخصصي",
    "Al Qunfudhah General Hospital":          "مستشفى القنفذة العام",
    "Al Shamaisi Hospital":                   "مستشفى الشميسي",
    "Alkamil General Hospital":               "مستشفى الكامل العام",
    "Almuzailif General Hospital":            "مستشفى المظيلف العام",
    "Heraa General Hospital":                 "مستشفى حراء العام",
    "Ibn Sina Hospital":                      "مستشفى ابن سينا",
    "Khalais General Hospital":               "مستشفى خليص العام",
    "King Abdulaziz Hospital":                "مستشفى الملك عبدالعزيز",
    "King Faisal Hospital":                   "مستشفى الملك فيصل",
    "Maternity & Children Hospital - Makkah": "مستشفى الولادة والأطفال - مكة",
    "Namerah Hospital":                       "مستشفى نمرة",
    "South Al-Qunfudhah Hospital":            "مستشفى جنوب القنفذة",
    "Thripan General Hospital":               "مستشفى ثريبان العام",
}
# مستشفيات مستبعدة من الصفحة والملفات (نفس استبعاد منصة قائمة الأسعار)
EXCLUDE = {"Al Shamaisi Hospital"}

NINES = re.compile(r"9+")
DIGITS = re.compile(r"\d+")
ACTIVE, DISC, NOTFOUND, NOGTIN = "نشط", "موقوف", "غير موجود في NPHIES", "بدون GTIN"
S_DISC, S_NF, S_ALL, S_ALT = "الأدوية الموقوفة", "غير موجود في NPHIES", "كل الأصناف", "البدائل المقترحة"

# مجموعات الشكل الصيدلاني — الترتيب مهم (EYE قبل DROPS، INJ قبل SOLUTION)
FORM_GROUPS = [
    ("EYE", ["EYE", "OPHTHALM"]), ("EAR", ["EAR"]), ("NASAL", ["NASAL"]), ("INH", ["INHAL", "AEROSOL", "NEBUL"]),
    ("INJ", ["INJECT", "INFUSION", "PARENTERAL"]), ("TAB", ["TABLET"]), ("CAP", ["CAPSULE"]), ("SUPP", ["SUPPOS"]),
    ("VAG", ["VAGINAL", "PESSAR"]), ("CREAM", ["CREAM"]), ("OINT", ["OINTMENT"]), ("GEL", ["GEL"]), ("LOTION", ["LOTION"]),
    ("PATCH", ["PATCH", "TRANSDERMAL"]), ("SACHET", ["GRANULE", "SACHET", "POWDER FOR ORAL"]),
    ("LIQ", ["SYRUP", "SUSPENSION", "ORAL SOLUTION", "ORAL DROPS", "ELIXIR", "SOLUTION"]),
]
MR = ["EXTENDED", "PROLONGED", "MODIFIED", "SUSTAINED", "DELAYED", "CONTROLLED", "GASTRO", "ENTERIC", "RETARD", " XR", " SR", " CR"]

def cell(v):
    return "" if v is None else str(v).strip()

def gkey(v):
    """مفتاح GTIN للمقارنة: أرقام فقط بدون أصفار بادئة؛ None لـ 999… وغير الأرقام."""
    s = cell(v)
    return s.lstrip("0") if DIGITS.fullmatch(s) and not NINES.fullmatch(s.lstrip("0")) else None

def rkey(v):
    """مفتاح رقم التسجيل: بدون رموز زائدة (مثل *) وبدون أصفار بادئة."""
    return re.sub(r"[^0-9A-Za-z\-]", "", cell(v)).upper().lstrip("0")

def pdate(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", cell(v))
    return datetime.date(int(m[3]), int(m[2]), int(m[1])) if m else None

def num(v):
    try: return float(cell(v))
    except ValueError: return None

def akey(ingr, strength, form, name):
    """مفتاح البديل: المادة الفعالة + التركيز + مجموعة الشكل (+ MR للممتد المفعول)."""
    ing = "|".join(sorted(re.sub(r"\s+", " ", x).strip() for x in cell(ingr).upper().split("|") if x.strip()))
    st = re.sub(r"\s+", "", cell(strength).upper())
    f = cell(form).upper()
    grp = next((k for k, ks in FORM_GROUPS if any(x in f for x in ks)), f)
    if any(x in f or x in " " + cell(name).upper() for x in MR): grp += "-MR"
    return (ing, st, grp) if ing and st else None

def slug(name):
    return re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")

def write_xlsx(path, sheets):
    """sheets = [(title, header, rows, widths), ...] — كل عنصر ورقة في نفس الملف."""
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    head = PatternFill("solid", fgColor="1F2A55")
    for title, header, rows, widths in sheets:
        ws = wb.create_sheet(title)
        ws.append(header)
        for r in rows: ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = head
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    wb.save(path)

def main():
    # ===== NPHIES =====
    nws = openpyxl.load_workbook(NPHIES_SRC).active
    NPH, BY_REG, NEW = {}, collections.defaultdict(list), 0
    for r in nws.iter_rows(min_row=2):
        v = [c.value for c in r]
        if r[0].fill is not None and r[0].fill.fill_type: NEW += 1   # الأدوية المظللة في التقرير
        # صفوف "updated-628…" نسخ قديمة لنفس الكود؛ السجل الحالي هو الكود بدون بادئة وله الأولوية
        old = not DIGITS.fullmatch(cell(v[1]))
        g = gkey(re.sub(r"\D", "", cell(v[1])))
        if not g or (old and g in NPH and not NPH[g]["old"]): continue
        d = pdate(v[3])
        NPH[g] = rec = {"g": g, "code": cell(v[1]), "name": cell(v[2]), "date": d, "disc": bool(d and d <= TODAY),
                        "price": cell(v[4]), "old": old, "ingr": cell(v[13]), "strength": cell(v[14]), "form": cell(v[9]),
                        "pack": cell(v[12]), "akey": akey(v[13], v[14], v[9], v[2])}
        if not old and cell(v[17]).upper() == "SFDA" and cell(v[18]): BY_REG[rkey(v[18])].append(rec)
    nph_disc = sum(x["disc"] for x in NPH.values())
    nph_date = (re.search(r"(\d+)\w*\s+(\w+)\s+(\d{4})", NPHIES_SRC.name) or [None])[0] or ""
    nph_last = max((x["date"] for x in NPH.values() if x["date"]), default=None)
    ALTS = collections.defaultdict(list)   # مفتاح البديل → الأدوية النشطة
    for x in NPH.values():
        if not x["disc"] and not x["old"] and x["akey"]: ALTS[x["akey"]].append(x)

    # ===== IDF (للمعلومة) =====
    idf_ws = next(ws for ws in openpyxl.load_workbook(IDF_SRC, read_only=True).worksheets if ws.title.upper().startswith("IDF"))
    idf_rows = [r for r in list(idf_ws.iter_rows(values_only=True))[1:] if r and cell(r[0])]
    idf_date = (re.search(r"\d{2}-\d{2}-\d{4}", idf_ws.title) or [""])[0]
    idf_gtins = {g for r in idf_rows for g in map(gkey, r[6:11]) if g}

    # ===== تقرير الأسعار =====
    rows = list(openpyxl.load_workbook(REPORT, read_only=True).active.iter_rows(values_only=True))
    hdr, rows = list(rows[0]), [r for r in rows[1:] if r and cell(r[1]) and cell(r[1]) not in EXCLUDE]
    by = collections.defaultdict(list)
    for r in rows: by[cell(r[1])].append(r)
    unknown = set(by) - set(HOSPITALS)
    if unknown: sys.exit(f"أسماء مستشفيات غير معرّفة في HOSPITALS: {unknown}")

    def classify(r):
        """يرجع (الحالة، سجل NPHIES المطابق أو None، طريقة المطابقة)."""
        g = gkey(r[5])
        if g and g in NPH:
            x = NPH[g]
            return (DISC if x["disc"] else ACTIVE), x, "GTIN"
        regs = BY_REG.get(rkey(r[3]), [])
        if regs and all(x["disc"] for x in regs):
            return DISC, max(regs, key=lambda x: x["date"]), "رقم التسجيل"
        act = [x for x in regs if not x["disc"]]
        if not act: return (NOTFOUND if g else NOGTIN), None, ""
        if len(act) == 1: return (NOTFOUND if g else NOGTIN), act[0], "رقم التسجيل"
        # رقم تسجيل واحد بعدة عبوات/أكواد — نعرضها كلها ليختار فريق التكويد حسب العبوة
        multi = {"code": " / ".join(x["code"] for x in act), "name": " / ".join(f"{x['name']} ({x['pack']})" for x in act),
                 "price": " / ".join(x["price"] for x in act), "multi": len(act)}
        return (NOTFOUND if g else NOGTIN), multi, "رقم التسجيل"

    def alternatives(x, have):
        """البدائل النشطة لدواء موقوف؛ have = أكواد GTIN النشطة في نفس المستشفى."""
        alts = [a for a in ALTS.get(x["akey"], []) if a["g"] != x["g"]]
        alts.sort(key=lambda a: (a["g"] not in have, a["g"] not in idf_gtins, num(a["price"]) if num(a["price"]) is not None else 1e12, a["name"]))
        seen, uniq = set(), []   # نفس الاسم والعبوة والسعر بأكواد مختلفة = بديل واحد في العرض
        for a in alts:
            k = (a["name"].upper(), a["pack"], a["price"])
            if k not in seen: seen.add(k); uniq.append(a)
        return uniq[:MAX_ALTS], len(uniq)

    fmt_d = lambda d: d.strftime("%d/%m/%Y") if d else ""
    recent_from = TODAY - datetime.timedelta(days=RECENT_DAYS)
    alt_txt = lambda a, have: f"{a['name']} ({a['code']}) {a['price']} SAR" + (" [متوفر في المستشفى]" if a["g"] in have else "") + (" [IDF]" if a["g"] in idf_gtins else "")
    h_disc = hdr + ["DISCONTINUE_DATE", "NPHIES CODE", "NPHIES DISPLAY", "طريقة المطابقة", "في قائمة IDF", "أُوقف حديثاً",
                    "المادة الفعالة", "التركيز", "عدد البدائل", "بديل متوفر في المستشفى", "البدائل المقترحة"]
    h_nf = hdr + ["NPHIES CODE (برقم التسجيل)", "NPHIES DISPLAY", "ملاحظة"]
    h_all = hdr + ["الحالة في NPHIES", "DISCONTINUE_DATE"]
    h_alt = ["Hospital Name", "Careware Item Code", "Careware Item Name", "Gtin Code (موقوف)", "DISCONTINUE_DATE",
             "البديل — NPHIES CODE", "البديل — DISPLAY", "التركيز", "الشكل", "العبوة", "السعر", "متوفر في المستشفى", "في قائمة IDF"]
    h_fix = ["Hospital Name", "Careware Item No", "Careware Item Code", "Careware Item Name", "Gtin Code الحالي",
             "Gtin Code الصحيح (NPHIES)", "NPHIES DISPLAY", "NPHIES PRICE", "Item Price", "نوع التصحيح"]
    W7 = [10, 30, 14, 16, 52, 18, 12]
    W_DISC = W7 + [16, 18, 34, 16, 12, 12, 30, 14, 10, 14, 90]
    W_NF, W_ALL = W7 + [22, 34, 40], W7 + [20, 16]
    W_ALT = [30, 16, 50, 18, 16, 18, 36, 14, 22, 12, 10, 14, 12]
    W_FIX = [30, 14, 16, 52, 18, 34, 60, 16, 12, 60]

    OUT.mkdir(exist_ok=True); HISTORY.mkdir(exist_ok=True)
    for old in OUT.glob("*.xlsx"): old.unlink()   # الملفات تُولَّد من جديد في كل تشغيل
    nph_name = "NPHIES_Drug_Report.xlsx"
    shutil.copy2(NPHIES_SRC, OUT / nph_name)
    idf_name = f"IDF_List_{idf_date[6:]}-{idf_date[3:5]}.xlsx" if idf_date else IDF_SRC.name
    shutil.copy2(IDF_SRC, OUT / idf_name)

    data, acc, drugs, items_js, fixes = [], collections.defaultdict(list), {}, [], []
    snapshot = {}
    for name in sorted(by, key=str.lower):
        items = by[name]
        cls = [classify(r) for r in items]
        have = {gkey(r[5]) for r, (st, _, _) in zip(items, cls) if st == ACTIVE}
        disc, nf, allr, altr = [], [], [], []
        c = collections.Counter()
        for r, (st, x, how) in zip(items, cls):
            c[st] += 1
            allr.append(list(r) + [st, fmt_d(x["date"]) if st == DISC else ""])
            if st == DISC:
                inidf = gkey(r[5]) in idf_gtins
                recent = bool(x["date"] and x["date"] >= recent_from)
                alts, n_alts = alternatives(x, have)
                in_h = sum(a["g"] in have for a in alts)
                c["inIdf"] += inidf; c["discReg"] += how != "GTIN"; c["recent"] += recent
                c["withAlt"] += n_alts > 0; c["altInHosp"] += in_h > 0
                disc.append(list(r) + [fmt_d(x["date"]), x["code"], x["name"], how, "نعم" if inidf else "لا", "نعم" if recent else "",
                                       x["ingr"], x["strength"], n_alts, "نعم" if in_h else "لا", " | ".join(alt_txt(a, have) for a in alts)])
                for a in alts:
                    altr.append([name, cell(r[3]), cell(r[4]), cell(r[5]), fmt_d(x["date"]), a["code"], a["name"], a["strength"],
                                 a["form"], a["pack"], a["price"], "نعم" if a["g"] in have else "لا", "نعم" if a["g"] in idf_gtins else "لا"])
                key = f"{cell(r[2])}|{cell(r[5])}"
                snapshot.setdefault(name, []).append(key)
                items_js.append({"h": slug(name), "no": cell(r[2]), "code": cell(r[3]), "name": cell(r[4]), "gtin": cell(r[5]),
                                 "price": cell(r[6]), "date": fmt_d(x["date"]), "nph": x["name"], "how": how, "idf": inidf,
                                 "recent": recent, "ingr": x["ingr"], "str": x["strength"], "nAlts": n_alts, "key": key,
                                 "alts": [{"name": a["name"], "code": a["code"], "price": a["price"], "pack": a["pack"],
                                           "inH": a["g"] in have, "idf": a["g"] in idf_gtins} for a in alts]})
                d = drugs.setdefault(x["code"], {"code": x["code"], "name": x["name"], "date": x["date"], "h": set(), "item": cell(r[4])})
                d["h"].add(name)
            else:
                if x is not None and st in (NOTFOUND, NOGTIN):
                    kind = "تحديث GTIN (رقم التسجيل موجود بكود مختلف)" if st == NOTFOUND else f"ربط مقترح ({cell(r[5]) or 'بدون GTIN'})"
                    if x.get("multi"): kind += f" — {x['multi']} أكواد لنفس رقم التسجيل: اختر حسب العبوة"
                    fixes.append([name, cell(r[2]), cell(r[3]), cell(r[4]), cell(r[5]), x["code"], x["name"], x["price"], cell(r[6]), kind])
                    c["fixable"] += 1
                if st == NOTFOUND:
                    c["nfReg"] += x is not None
                    nf.append(list(r) + ([x["code"], x["name"], "رقم التسجيل موجود في NPHIES بكود GTIN مختلف — يحتاج تحديث"] if x
                                         else ["", "", "لا يوجد GTIN ولا رقم تسجيل مطابق في NPHIES"]))
        acc[S_DISC] += disc; acc[S_NF] += nf; acc[S_ALL] += allr; acc[S_ALT] += altr
        fn = f"{slug(name)}.xlsx"
        write_xlsx(OUT / fn, [(S_DISC, h_disc, disc, W_DISC), (S_ALT, h_alt, altr, W_ALT), (S_NF, h_nf, nf, W_NF), (S_ALL, h_all, allr, W_ALL)])
        g5 = [cell(r[5]) for r, (st, _, _) in zip(items, cls) if st == NOGTIN]
        d = {
            "en": name, "ar": HOSPITALS[name], "id": slug(name), "file": fn, "size": (OUT / fn).stat().st_size,
            "total": len(items), "active": c[ACTIVE], "disc": c[DISC], "notfound": c[NOTFOUND], "nogtin": c[NOGTIN],
            "discReg": c["discReg"], "inIdf": c["inIdf"], "nfReg": c["nfReg"], "recent": c["recent"],
            "withAlt": c["withAlt"], "altInHosp": c["altInHosp"], "fixable": c["fixable"],
            "unlisted": sum(g == "Unlisted" for g in g5), "unmapped": sum(g == "UNMAPPED" for g in g5),
            "nines": sum(bool(DIGITS.fullmatch(g) and NINES.fullmatch(g.lstrip("0"))) for g in g5),
        }
        d["invalid"] = d["nogtin"] - d["unlisted"] - d["unmapped"] - d["nines"]
        data.append(d)

    # ===== المقارنة الشهرية =====
    rep_date = (re.search(r"\d{1,2}-\d{1,2}-\d{4}", REPORT.name) or [""])[0]
    snap_id = f"{rep_date}__{slug(nph_date)}"
    (HISTORY / f"{snap_id}.json").write_text(json.dumps({"report": rep_date, "nphies": nph_date, "created": TODAY.isoformat(),
                                                          "disc": snapshot}, ensure_ascii=False), encoding="utf-8")
    prev = sorted((p for p in HISTORY.glob("*.json") if p.stem != snap_id), key=lambda p: p.stat().st_mtime)
    trend = None
    if prev:
        old = json.loads(prev[-1].read_text(encoding="utf-8"))
        trend = {"report": old["report"], "nphies": old["nphies"], "new": 0, "fixed": 0}
        for d in data:
            now, before = set(snapshot.get(d["en"], [])), set(old["disc"].get(d["en"], []))
            d["newDisc"], d["fixed"] = len(now - before), len(before - now)
            trend["new"] += d["newDisc"]; trend["fixed"] += d["fixed"]
            for it in items_js:
                if it["h"] == d["id"] and it["key"] not in before: it["isNew"] = True

    # ===== الملفات المجمّعة =====
    top = sorted(drugs.values(), key=lambda d: (-len(d["h"]), d["name"].lower()))
    drug_rows = [[d["code"], d["name"], d["item"], fmt_d(d["date"]), len(d["h"]), " · ".join(sorted(d["h"], key=str.lower))] for d in top]
    allf = "All_Hospitals_Discontinued.xlsx"
    write_xlsx(OUT / allf, [(S_DISC, h_disc, acc[S_DISC], W_DISC),
                            ("ملخص حسب الدواء", ["NPHIES CODE", "NPHIES DISPLAY", "Careware Item Name", "DISCONTINUE_DATE", "عدد المستشفيات", "المستشفيات"],
                             drug_rows, [18, 34, 52, 16, 14, 90]),
                            (S_ALT, h_alt, acc[S_ALT], W_ALT),
                            (S_NF, h_nf, acc[S_NF], W_NF), (S_ALL, h_all, acc[S_ALL], W_ALL)])
    fixf = "Code_Corrections.xlsx"
    fixes.sort(key=lambda r: (r[0].lower(), r[9], r[3].lower()))
    write_xlsx(OUT / fixf, [("تصحيح الأكواد", h_fix, fixes, W_FIX)])

    price_meta, price_data = pricing()
    ver = hashlib.md5(b"".join(f.read_bytes() for f in sorted(OUT.rglob("*.xlsx")))).hexdigest()[:10]
    meta = {"v": ver, "generated": TODAY.isoformat(), "updatedAt": NOW.strftime("%Y-%m-%dT%H:%M"), "report": rep_date, "rows": len(rows), "recentDays": RECENT_DAYS,
            "allFile": allf, "allSize": (OUT / allf).stat().st_size, "drugs": len(drugs),
            "fixFile": fixf, "fixSize": (OUT / fixf).stat().st_size, "fixes": len(fixes),
            "fixGtin": sum(r[9].startswith("تحديث") for r in fixes), "trend": trend,
            "nphies": {"file": nph_name, "date": nph_date, "size": (OUT / nph_name).stat().st_size, "count": len(NPH),
                       "disc": nph_disc, "new": NEW, "last": fmt_d(nph_last)},
            "idf": {"file": idf_name, "date": idf_date, "size": (OUT / idf_name).stat().st_size, "count": len(idf_rows)}}
    topj = [{"code": d["code"], "name": d["name"], "item": d["item"], "date": fmt_d(d["date"]), "n": len(d["h"]),
             "h": [HOSPITALS[x] for x in sorted(d["h"], key=str.lower)]} for d in top[:20]]
    for it in items_js: it.pop("key")
    (HERE / "data.js").write_text("// يُولَّد تلقائياً بواسطة build.py — لا تعدّل يدوياً\nconst META = " + json.dumps(meta, ensure_ascii=False) +
                                  ";\nconst TOP = " + json.dumps(topj, ensure_ascii=False) +
                                  ";\nconst ITEMS = " + json.dumps(items_js, ensure_ascii=False, separators=(",", ":")) +
                                  ";\nconst DATA = " + json.dumps(data, ensure_ascii=False, indent=1) +
                                  ";\nconst PRICE_META = " + json.dumps(price_meta, ensure_ascii=False) +
                                  ";\nconst PRICE_DATA = " + json.dumps(price_data, ensure_ascii=False, indent=1) + ";\n", encoding="utf-8")
    page = HERE / "index.html"
    if page.exists():
        page.write_text(re.sub(r'src="data\.js(\?v=[^"]*)?"', f'src="data.js?v={ver}"', page.read_text(encoding="utf-8")), encoding="utf-8")
    for d in data:
        print(f"{d['en']:40} disc={d['disc']:3} recent={d['recent']:2} withAlt={d['withAlt']:3} altInHosp={d['altInHosp']:3} fixable={d['fixable']:3}")
    print(f"discontinued={sum(d['disc'] for d in data)} drugs={len(drugs)} fixes={len(fixes)} alt-rows={len(acc[S_ALT])} trend={trend}")


# =====================================================================
#  منصة قائمة الأسعار (مدمجة من RcmFile) — من نفس ملف Price List Report
# =====================================================================
# ملفات المستشفيات لمقارنة غير المسعّر (اختياري — إن لم يوجد المجلد تُخفى المقارنة)
HOSP_DIR = Path("/Users/yahya/Desktop/جديد التكويد والمشروع الاخير /متابعه نهائية لتكويد/hospitals-portal/files")
OUT_P = OUT / "pricing"
# اسم المستشفى في التقرير → اسم ملف المستشفى للمقارنة (أو None)
HOSP_FILES = {
    "AJYAD EMERGENCY HOSPITAL": None, "Al Noor Specialist Hospital": "Al-Noor_Specialist_Hospital",
    "Al Qunfudhah General Hospital": "Al-Qunfudhah_General_Hospital", "Al Shamaisi Hospital": None,
    "Alkamil General Hospital": "Alkamil_Hospital", "Almuzailif General Hospital": "Al-Muzaylif_Hospital",
    "Heraa General Hospital": "Hera_General_Hospital", "Ibn Sina Hospital": "Ibn_Sina_Hospital",
    "Khalais General Hospital": "Khulais_Hospital", "King Abdulaziz Hospital": "King_Abdulaziz_Hospital",
    "King Faisal Hospital": "King_Faisal_Hospital", "Maternity & Children Hospital - Makkah": "Maternity_Children_Hospital",
    "Namerah Hospital": "Namirah_Hospital", "South Al-Qunfudhah Hospital": "South_Al-Qunfudhah_Hospital",
    "Thripan General Hospital": "Thariban_Hospital",
}
UNMAPPED, UNPRICED, UNLISTED = "UNMAPPED", "UNPRICED", "Unlisted"
DEFAULT_GTIN, ZERO_PRICE, ZERO_SHEET = "99999999999999", "0", "كود 999 وسعر 0"
W_P = [10, 30, 14, 16, 48, 18, 12]

def pricing():
    """يقسّم التقرير حسب المستشفى: المسعّر وغير المسعّر وUNMAPPED وUnlisted وكود 999 بسعر 0."""
    def keys(v):
        s = cell(v); return {s, s.lstrip("0")} - {""}
    rows = list(openpyxl.load_workbook(REPORT, read_only=True).active.iter_rows(values_only=True))
    hdr, rows = list(rows[0]), [r for r in rows[1:] if r and cell(r[1]) and cell(r[1]) not in EXCLUDE]
    by = collections.defaultdict(list)
    for r in rows: by[cell(r[1])].append(r)
    OUT_P.mkdir(parents=True, exist_ok=True)
    for old in OUT_P.glob("*.xlsx"): old.unlink()
    use_hosp = HOSP_DIR.is_dir()
    data, acc = [], collections.defaultdict(list)
    for name in sorted(by, key=str.lower):
        items = [list(r) for r in by[name]]
        sheets = {
            "كل الأصناف":          items,
            "UNPRICED فقط":        [r for r in items if cell(r[6]) == UNPRICED and cell(r[5]) != UNMAPPED],
            "UNMAPPED فقط":        [r for r in items if cell(r[5]) == UNMAPPED and cell(r[6]) != UNPRICED],
            "UNMAPPED + UNPRICED": [r for r in items if cell(r[5]) == UNMAPPED and cell(r[6]) == UNPRICED],
            ZERO_SHEET:            [r for r in items if NINES.fullmatch(cell(r[5])) and cell(r[6]) == ZERO_PRICE],
            "Unlisted":            [r for r in items if cell(r[5]) == UNLISTED],
        }
        for k, v in sheets.items(): acc[k] += v
        matched, fname = None, HOSP_FILES.get(name)
        if use_hosp and fname and (HOSP_DIR / f"{fname}.xlsx").exists():
            hr = [x for x in list(openpyxl.load_workbook(HOSP_DIR / f"{fname}.xlsx", read_only=True).active.iter_rows(values_only=True))[1:] if any(x)]
            codes = set().union(*(keys(x[2]) | keys(x[8]) | keys(x[0]) for x in hr))
            gt = {cell(x[7]) for x in hr} - {"", DEFAULT_GTIN}
            matched = sum(1 for r in sheets["UNPRICED فقط"] + sheets["UNMAPPED + UNPRICED"] if keys(r[3]) & codes or cell(r[5]) in gt)
        fn = f"{slug(name)}.xlsx"
        write_xlsx(OUT_P / fn, [(k, hdr, v, W_P) for k, v in sheets.items()])
        both = len(sheets["UNMAPPED + UNPRICED"]); total = len(items); un = len(sheets["UNPRICED فقط"]) + both
        data.append({
            "en": name, "ar": HOSPITALS[name], "id": "pl-" + slug(name), "file": fn, "size": (OUT_P / fn).stat().st_size,
            "total": total, "unpriced": un, "priced": total - un,
            "unmapped": len(sheets["UNMAPPED فقط"]) + both, "both": both,
            "unpricedOnly": len(sheets["UNPRICED فقط"]), "unmappedOnly": len(sheets["UNMAPPED فقط"]),
            "zero": len(sheets[ZERO_SHEET]), "unlisted": len(sheets["Unlisted"]),
            "linked": sum(1 for r in items if DIGITS.fullmatch(cell(r[5])) and not NINES.fullmatch(cell(r[5]))),
            "nines": sum(1 for r in items if NINES.fullmatch(cell(r[5]))), "matched": matched,
        })
    allf = "All_Hospitals_Pricing.xlsx"
    write_xlsx(OUT_P / allf, [(k, hdr, v, W_P) for k, v in acc.items()])
    meta = {"rows": len(rows), "allFile": allf, "allSize": (OUT_P / allf).stat().st_size, "hospFiles": use_hosp}
    for d in data:
        print(f"[pricing] {d['en']:40} total={d['total']:5} UNPRICED={d['unpriced']:4} UNMAPPED={d['unmapped']:4} Unlisted={d['unlisted']:4} 999+0={d['zero']}")
    return meta, data

if __name__ == "__main__":
    main()
