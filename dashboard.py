# -*- coding: utf-8 -*-
"""
لوحة متابعة المحصّلين (dashboard.py)

نسخة عرض ثانية لنفس أداة ربط النشاط بالمكالمات:
- نفس خط المعالجة والحسابات بالحرف (نسخة كاملة داخل هذا الملف، بدون import لأي ملف تاني).
- عرض مختلف تماماً: صفحة بيضاء، الشعار على اليمين، ملفات الإدخال الثلاثة جنب بعض
  فوق، وتحتها شبكة رسوم بألوان أزرق لمقارنة كل المحصّلين.

كل القواعد محفوظة زي ما هي:
- المطابقة برقم الهاتف المُطبّع (9 أرقام) وبنفس اليوم فقط.
- Call Script (711) محاولة فقط، وتُنسب للمحصّل صاحب العميل في نفس اليوم.
- العميل يُنسب لكاتب الافادة، والوارد يُحسب (بالأرجل).
- الوقت المهدر: كل فجوة تُخصم منها 7 دقائق ثم يُخصم بريك 45 دقيقة.
- تقسيم الفترات عند 1:00 م.
- المكالمات الناجحة تُترك فارغة (تُعبّأ يدوياً).
"""

# ======================================================================
# خط المعالجة الأصلي (منقول بالحرف من app.py — نسخة v7 بعمود وقت الرنين)
# ======================================================================
import io
import re
from pathlib import Path
import pandas as pd

# ---------- أسماء الأعمدة المضافة (مطابقة لملف activity_23days_v2) ----------
COL_ATT = "عدد محاولات الاتصال (صادر)"
COL_ANS = "عدد المكالمات المردود عليها"
COL_UNANS = "عدد غير المردود عليها"
COL_TOT = "إجمالي مدة المكالمات"
COL_RING = "وقت الرنين"
COL_MAX = "أطول مكالمة"
COL_INB = "مكالمات واردة من العميل"
COL_ACTUAL = "مكالمة فعلية؟"
COL_ATTEMPT = "محاولة اتصال؟"
COL_SUCCESS = "المكالمات الناجحة"
COL_REPLY = "حالة الرد"
COL_NOATT = "افادات بدون محاولة اتصال"
ADDED_COLS = [COL_ATT, COL_ANS, COL_UNANS, COL_TOT, COL_RING, COL_MAX,
              COL_INB, COL_ACTUAL, COL_ATTEMPT, COL_SUCCESS, COL_REPLY, COL_NOATT]

SCRIPT_NOTE = "Call Script auto-call"
NOROUTE_NOTE = "No route to destination - no Dialed pattern, clean number used"


# ---------- التطبيع والمساعدات ----------
def norm_phone(x):
    """تطبيع الرقم إلى 9 أرقام سعودية (5xxxxxxxx) أو None."""
    d = re.sub(r"\D", "", str(x))
    if d.startswith("0"):
        d = d.lstrip("0")
    if len(d) > 9:
        d = d[-9:]
    return d if len(d) == 9 else None


def talk_secs(s):
    try:
        h, m, sec = str(s).split(":")
        return int(h) * 3600 + int(m) * 60 + int(float(sec))
    except Exception:
        return 0


def fmt_dur(s):
    return "%d:%02d:%02d" % (s // 3600, s % 3600 // 60, s % 60)


def client_id(x):
    return str(x).split(".")[0].strip()


# ---------- ملف الأرقام: رقم -> مجموعة عملاء (كل الأوراق) ----------
def build_phone_map(map_file):
    sheets = pd.read_excel(map_file, sheet_name=None, dtype=str)
    num2clients = {}
    for name, df in sheets.items():
        df = df.rename(columns=str.strip)
        if "Phone" not in df.columns or "Debitor" not in df.columns:
            continue
        for ph, deb in zip(df["Phone"], df["Debitor"]):
            n = norm_phone(ph)
            if n and pd.notna(deb) and str(deb).strip():
                num2clients.setdefault(n, set()).add(client_id(deb))
    return num2clients


# ---------- قراءة ملف المكالمات (CSV أو XLSX) ----------
def read_calls(calls_file, filename=""):
    name = (filename or getattr(calls_file, "name", "") or "").lower()
    if name.endswith(".csv"):
        return pd.read_csv(calls_file, dtype=str, encoding="utf-8-sig")
    xl = pd.ExcelFile(calls_file)
    sheet = xl.sheet_names[0]
    for s in xl.sheet_names:
        if "call_reports" in s:
            sheet = s
            break
    return xl.parse(sheet)


# ---------- تنظيف المكالمات وتصنيفها ----------
def clean_calls(calls, num2clients):
    """يرجع DataFrame منظم: صف لكل مكالمة (غير Internal) مع الرقم المطبّع
    والعملاء المطابقون والنوع (out/script/in/inq) والتاريخ."""
    rows = []
    for _, r in calls.iterrows():
        d = str(r["Direction"])
        if d not in ("Outbound", "Inbound", "Inbound Queue"):
            continue
        det = str(r["Call Activity Details"])
        to = str(r["To"])
        note = ""
        if "Call Script" in to and d == "Outbound":
            # مكالمة سكربت آلية: الرقم في From، تُحسب محاولة فقط
            num, kind = norm_phone(r["From"]), "script"
            note = SCRIPT_NOTE
        elif d == "Outbound":
            m2 = re.search(r"Dialed:\s*\((\d+)\)", det)
            if m2:
                num = norm_phone(m2.group(1))
                if num is None:
                    note = "رقم غير قياسي: " + m2.group(1)
            else:
                num = norm_phone(r["To"])
                if num and "No route" in det:
                    note = NOROUTE_NOTE
            kind = "out"
        else:
            num = norm_phone(r["From"])
            kind = "in" if d == "Inbound" else "inq"
            if num is None:
                note = "رقم غير قياسي: " + str(r["From"])
        ext = r["To"] if (d != "Outbound" or kind == "script") else r["From"]
        debs = sorted(num2clients.get(num, ())) if num else []
        rows.append({
            "Call Time": r["Call Time"],
            "Direction": d,
            "Status": str(r["Status"]),
            "Talking": r["Talking"],
            "Ringing": r["Ringing"],
            "Extension": ext,
            "Phone (9 digits)": num or "",
            "Debtor(s)": ",".join(debs),
            "Note": note,
            "kind": kind,
            "talk": talk_secs(r["Talking"]),
            "ring": ring_secs(r["Ringing"]),
            "date": pd.to_datetime(r["Call Time"]).date(),
        })
    return pd.DataFrame(rows)


# ---------- التجميع لكل (عميل, يوم) ----------
def aggregate(cleaned):
    cols = ["client", "date", "att", "ans", "unans", "tot", "rng", "mx", "inb", "inans"]
    if len(cleaned) == 0:
        return pd.DataFrame(columns=cols)
    cl = cleaned.rename(columns={"Debtor(s)": "debtors"})
    recs = []
    for r in cl.itertuples(index=False):
        for c in r.debtors.split(","):
            if c:
                recs.append((c, r.date, r.kind, r.Status, r.talk, r.ring))
    df = pd.DataFrame(recs, columns=["client", "date", "kind", "status", "talk",
                                     "ring"])
    if len(df) == 0:
        return pd.DataFrame(columns=cols)

    def agg(x):
        out_mask = x["kind"] == "out"
        ans_mask = out_mask & (x["status"] == "Answered")
        in_ans = x["kind"].isin(["in"]) & (x["status"] == "Answered") & (x["talk"] > 0)
        return pd.Series({
            # المحاولات = الصادر + السكربت (السكربت محاولة فقط)
            "att": x["kind"].isin(["out", "script"]).sum(),
            # المردود/غير المردود: الصادر العادي فقط (بدون السكربت)
            "ans": ans_mask.sum(),
            "unans": (out_mask & (x["status"] != "Answered")).sum(),
            "tot": x.loc[ans_mask, "talk"].sum(),
            # وقت الرنين لنفس المكالمات المحسوبة في tot (نفس الماسك)
            "rng": x.loc[ans_mask, "ring"].sum(),
            "mx": x.loc[ans_mask, "talk"].max() if ans_mask.any() else 0,
            # الوارد بالأرجل: Inbound + Inbound Queue
            "inb": x["kind"].isin(["in", "inq"]).sum(),
            # وارد فعلي: تم الرد عليه بمدة تحدث > 0
            "inans": in_ans.sum(),
        })

    return df.groupby(["client", "date"]).apply(agg, include_groups=False).reset_index()


def enrich_activity(act, agg):
    """يرجع نسخة من النشاط مع الأعمدة التسعة المضافة، بمطابقة (عميل, يوم)."""
    act = act.copy()
    act["_date"] = pd.to_datetime(act["Created on"]).dt.date
    act["_client"] = act["Debtor"].map(client_id)
    m = act.merge(agg, left_on=["_client", "_date"], right_on=["client", "date"],
                  how="left")
    for c in ["att", "ans", "unans", "tot", "rng", "mx", "inb", "inans"]:
        m[c] = m[c].fillna(0).astype(int)
    m[COL_ATT] = m["att"]
    m[COL_ANS] = m["ans"]
    m[COL_UNANS] = m["unans"]
    m[COL_TOT] = m["tot"].map(fmt_dur)
    m[COL_RING] = m["rng"].map(fmt_dur)
    m[COL_MAX] = m["mx"].map(fmt_dur)
    m[COL_INB] = m["inb"]
    m[COL_ACTUAL] = ["مكالمة فعلية" if (a > 0 or ia > 0) else "لا يوجد مكالمة فعلية"
                     for a, ia in zip(m["ans"], m["inans"])]
    m[COL_ATTEMPT] = ["فيه محاولة اتصال" if (t > 0 or i > 0) else "لا يوجد محاولة"
                      for t, i in zip(m["att"], m["inb"])]
    # المكالمات الناجحة: تُترك فارغة (تعبئها نوران يدوياً)
    m[COL_SUCCESS] = None
    # حالة الرد: أي مكالمة مردود عليها (صادر أو وارد) = تم الرد
    m[COL_REPLY] = ["تم الرد" if (a > 0 or ia > 0)
                    else ("لم يتم الرد" if (t > 0 or i > 0) else "لا توجد محاولة")
                    for a, ia, t, i in zip(m["ans"], m["inans"], m["att"], m["inb"])]
    m[COL_NOATT] = ["بدون محاولة اتصال" if (t == 0 and i == 0) else "فيه محاولة"
                    for t, i in zip(m["att"], m["inb"])]
    m = m.drop(columns=["_date", "_client", "client", "date",
                        "att", "ans", "unans", "tot", "rng", "mx", "inb", "inans"])
    return m


def missing_map_view(act, num2clients):
    """عملاء موجودون في النشاط وليس لهم أي رقم في ملف الأرقام."""
    known = set()
    for s in num2clients.values():
        known |= s
    act = act.copy()
    act["_client"] = act["Debtor"].map(client_id)
    miss = act[~act["_client"].isin(known)]
    if len(miss) == 0:
        return pd.DataFrame(columns=["Debtor", "Debitor Name",
                                     "عدد صفوف النشاط", "أيام النشاط"])
    g = miss.groupby("_client").agg(
        **{"Debitor Name": ("Debitor Name", "first"),
           "عدد صفوف النشاط": ("_client", "size"),
           "أيام النشاط": ("Created on", lambda s: s.astype(str).str[:10].nunique())}
    ).reset_index().rename(columns={"_client": "Debtor"})
    return g[["Debtor", "Debitor Name", "عدد صفوف النشاط", "أيام النشاط"]]


# ---------- المعالجة الكاملة (تُستخدم من الواجهة ومن الاختبارات) ----------
def process(activity_file, map_file, calls_file, calls_filename=""):
    """يرجع (enriched_df, cleaned_df, missing_df, summary_dict)."""
    num2clients = build_phone_map(map_file)
    calls = read_calls(calls_file, calls_filename)
    cleaned = clean_calls(calls, num2clients)
    agg = aggregate(cleaned)
    act = pd.read_excel(activity_file, dtype=str)
    enriched = enrich_activity(act, agg)
    missing = missing_map_view(act, num2clients)
    summary = {
        "rows": len(enriched),
        "calls_clean": len(cleaned),
        "script_calls": int((cleaned["kind"] == "script").sum()) if len(cleaned) else 0,
        "unmatched_calls": int((cleaned["Debtor(s)"] == "").sum()) if len(cleaned) else 0,
        "missing_clients": len(missing),
        "actual": int((enriched[COL_ACTUAL] == "مكالمة فعلية").sum()),
        "attempts": int((enriched[COL_ATTEMPT] == "فيه محاولة اتصال").sum()),
    }
    return enriched, cleaned, missing, summary


# ---------- بناء ملف الإكسل الناتج ----------
def build_output_workbook(enriched, cleaned, missing):
    """يبني ملف النشاط وورقة العملاء بدون أرقام، دون تصدير المكالمات المنظفة."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        enriched.to_excel(writer, sheet_name="Sheet1", index=False)
        book = writer.book
        bold = book.add_format({"bold": True})
        wsen = writer.sheets["Sheet1"]
        for i, h in enumerate(enriched.columns):
            wsen.write(0, i, h, bold)
            wsen.set_column(i, i, 22)

        summ = build_collector_summary(enriched)
        summ.to_excel(writer, sheet_name="مجمع المحصلين", index=False)
        wss = writer.sheets["مجمع المحصلين"]
        for i, h in enumerate(summ.columns):
            wss.write(0, i, h, bold)
            wss.set_column(i, i, 34 if i == 0 else 20)

        if len(missing):
            missing.to_excel(writer, sheet_name="عملاء بدون أرقام في الشيت",
                             index=False)
            wsm = writer.sheets["عملاء بدون أرقام في الشيت"]
            for i, h in enumerate(missing.columns):
                wsm.write(0, i, h, bold)
        else:
            wsm = book.add_worksheet("عملاء بدون أرقام في الشيت")
            wsm.write(0, 0, "كل عملاء النشاط لهم أرقام في ملف الأرقام", bold)
    return out.getvalue()


# ======================================================================
# أداء المحصّلين (Collectors performance)
# ======================================================================
COLLECTOR_COL = "Created by"


def ring_secs(s):
    return talk_secs(s)


def attribute_calls(cleaned, act):
    """يربط كل مكالمة صادرة (غير السكربت) بالمحصّل عبر: المكالمة -> العميل
    (من ملف الأرقام) -> صفوف نشاط نفس العميل في نفس اليوم -> Created by.
    - المكالمة تُحسب مرة واحدة لكل محصّل (حتى لو الرقم يخص أكثر من عميل له).
    - لو عميل له صفوف عند أكثر من محصّل في نفس اليوم: تُنسب المكالمة للمحصّل
      صاحب أول صف نشاط في ذلك اليوم (الأقدم وقتاً)، وتُسجَّل الحالة.
    يرجع (calls_attr, info). calls_attr: صف لكل (مكالمة، عميل، محصّل)."""
    a = act.copy()
    a["_date"] = pd.to_datetime(a["Created on"]).dt.date
    a["_client"] = a["Debtor"].map(client_id)
    a["_ts"] = pd.to_datetime(a["Created on"])
    a = a.sort_values("_ts")
    # لكل (عميل، يوم): كل محصّل كتب عند العميل افادة يُحسب له العميل
    # (بدون مشاركة بين المحصّلين: المكالمة تُنسب لصاحب الافادة لا لمن اتصل)
    owner = a.drop_duplicates(["_client", "_date", COLLECTOR_COL])[
        ["_client", "_date", COLLECTOR_COL]].rename(
        columns={COLLECTOR_COL: "collector"}).reset_index(drop=True)
    owner["n_collectors"] = owner.groupby(["_client", "_date"])["collector"].transform("nunique")

    out = cleaned[cleaned["kind"].isin(["out", "script"])].copy()
    out["call_id"] = out.index
    out["ring"] = out["Ringing"].map(ring_secs)
    out["answered"] = (out["Status"] == "Answered") & (out["kind"] != "script")
    out["debtors_l"] = out["Debtor(s)"].str.split(",")
    ex = out.explode("debtors_l").rename(columns={"debtors_l": "client"})
    ex = ex[ex["client"].notna() & (ex["client"] != "")]
    m = ex.merge(owner, left_on=["client", "date"],
                 right_on=["_client", "_date"] if False else ["_client", "_date"],
                 how="left") if False else ex.merge(
        owner.rename(columns={"_client": "client", "_date": "date"}),
        on=["client", "date"], how="left")
    matched = m[m["collector"].notna()]
    # مكالمة واحدة لكل محصّل
    dedup = matched.sort_values("client").drop_duplicates(["call_id", "collector"])
    info = {
        "out_calls": int((out["kind"] == "out").sum()),
        "out_no_client": int(((out["Debtor(s)"] == "") & (out["kind"] == "out")).sum()),
        "out_client_no_activity_that_day": int(
            out.loc[out["kind"] == "out", "call_id"].isin(ex["call_id"]).sum()
            - matched.loc[matched["kind"] == "out", "call_id"].nunique()),
        "out_attributed": int(matched.loc[matched["kind"] == "out", "call_id"].nunique()),
        "script_attributed": int(matched.loc[matched["kind"] == "script", "call_id"].nunique()),
        "calls_to_multi_collector_client_day": int(
            matched.loc[matched["n_collectors"] > 1, "call_id"].nunique()),
        "client_days_multi_collector": int((owner.drop_duplicates(["_client", "_date"])["n_collectors"] > 1).sum()),
        "script_calls": int((cleaned["kind"] == "script").sum()),
        "script_ring_secs": int(cleaned.loc[cleaned["kind"] == "script",
                                            "Ringing"].map(ring_secs).sum()),
    }
    return matched, owner, info


def _fmt_hms(s):
    s = int(s)
    return "%d:%02d:%02d" % (s // 3600, s % 3600 // 60, s % 60)


def collector_performance(cleaned, act, num2clients):
    """يرجع (daily, total, info). كل عميل يُحسب مرة واحدة."""
    matched, owner, info = attribute_calls(cleaned, act)
    a = act.copy()
    a["date"] = pd.to_datetime(a["Created on"]).dt.date
    a["client"] = a["Debtor"].map(client_id)
    known = set()
    for s in num2clients.values():
        known |= s
    a["no_num"] = ~a["client"].isin(known)

    # كل عميل-يوم يُنسب لكل محصّل عنده صف (للعدّ في "بدون أرقام")
    act_cd = a.drop_duplicates(["client", "date", COLLECTOR_COL])

    # الصادر + الوارد: كل مكالمة تُنسب للمحصّل صاحب الافادة (مرة لكل محصّل).
    calls_out = matched.drop_duplicates(["call_id", "collector"])[
        ["call_id", "collector", "date", "answered", "ring", "talk"]].copy()
    inbound = cleaned[cleaned["kind"].isin(["in", "inq"])].copy()
    inbound["call_id"] = inbound.index
    _in_ct = pd.Series(dtype=int)
    if len(inbound):
        inbound["debtors_l"] = inbound["Debtor(s)"].str.split(",")
        inbound = inbound.explode("debtors_l").rename(columns={"debtors_l": "client"})
        inbound = inbound[inbound["client"].notna() & (inbound["client"] != "")]
        inbound = inbound.merge(
            owner.rename(columns={"_client": "client", "_date": "date"}),
            on=["client", "date"], how="inner")
        inbound["ans"] = (inbound["Status"] == "Answered") & (inbound["talk"] > 0) & (inbound["kind"] == "in")
        in_calls = inbound.drop_duplicates(["call_id", "collector"]).copy()
        # الوقت من رجل الوارد الفعلي فقط (لتفادي تكرار رجل الطابور)
        in_calls["ring"] = [ring_secs(r) if k == "in" else 0
                            for r, k in zip(in_calls["Ringing"], in_calls["kind"])]
        in_calls["talk"] = [t if k == "in" else 0
                            for t, k in zip(in_calls["talk"], in_calls["kind"])]
        _in_ct = in_calls[in_calls["kind"] == "in"].groupby("collector").size()
        in_calls = in_calls.rename(columns={"ans": "answered"})[
            ["call_id", "collector", "date", "answered", "ring", "talk"]]
        in_calls["call_id"] = in_calls["call_id"].astype(str) + "_in"
    else:
        in_calls = calls_out.iloc[0:0]
    calls_out["call_id"] = calls_out["call_id"].astype(str)
    calls1 = pd.concat([calls_out, in_calls], ignore_index=True)
    calls1["answered"] = calls1["answered"].astype(bool)
    calls1 = calls1.assign(total=calls1["ring"] + calls1["talk"])

    # للعملاء: اتصال بأي اتجاه يُحسب. الردّ = صادر مجاب أو وارد مجاب
    # بمدة تحدث فعلية، ويُنسب للمحصّل صاحب الافادة.
    cd_out = matched.groupby(["collector", "date", "client"]).agg(
        ans=("answered", "any")).reset_index()
    if len(inbound):
        cd_in = inbound.groupby(["collector", "date", "client"]).agg(
            ans=("ans", "any")).reset_index()
        cd = pd.concat([cd_out, cd_in], ignore_index=True).groupby(
            ["collector", "date", "client"], as_index=False).agg(
                ans=("ans", "any"))
    else:
        cd = cd_out

    def build(keys):
        g = calls1.groupby(keys).agg(
            attempts=("call_id", "size"),
            answered=("answered", "sum"),
            ring=("ring", "sum"), talk=("talk", "sum")).reset_index()
        g["unanswered"] = g["attempts"] - g["answered"]
        g["total"] = g["ring"] + g["talk"]
        return g

    daily = build(["collector", "date"])
    c = cd.groupby(["collector", "date"]).agg(
        clients_contacted=("client", "nunique"),
        clients_answered=("ans", "sum")).reset_index()
    daily = daily.merge(c, on=["collector", "date"], how="outer")
    nn = act_cd.groupby([COLLECTOR_COL, "date"]).agg(
        activity_rows=("client", "size"),
        clients_no_numbers=("no_num", "sum")).reset_index().rename(
        columns={COLLECTOR_COL: "collector"})
    daily = nn.merge(daily, on=["collector", "date"], how="outer")

    # الإجمالي: كل عميل مرة واحدة على مستوى الفترة
    tot = build(["collector"])
    cdt = cd.groupby(["collector", "client"]).agg(ans=("ans", "any")).reset_index()
    ct = cdt.groupby("collector").agg(
        clients_contacted=("client", "nunique"),
        clients_answered=("ans", "sum")).reset_index()
    nnt = act_cd.drop_duplicates(["client", COLLECTOR_COL]).groupby(
        COLLECTOR_COL).agg(
        clients_in_activity=("client", "nunique"),
        clients_no_numbers=("no_num", "sum")).reset_index().rename(
        columns={COLLECTOR_COL: "collector"})

    attempted_clients = {
        collector: set(group["client"].astype(str))
        for collector, group in cd.groupby("collector")
    }
    activity_clients = {
        collector: set(group["client"].astype(str))
        for collector, group in act_cd.groupby(COLLECTOR_COL)
    }
    no_attempt_counts = {
        collector: len(clients - attempted_clients.get(collector, set()))
        for collector, clients in activity_clients.items()
    }

    days = daily[daily["attempts"].fillna(0) > 0].groupby("collector")["date"].nunique()
    total = nnt.merge(tot, on="collector", how="outer").merge(
        ct, on="collector", how="outer")
    total["active_days"] = total["collector"].map(days).fillna(0).astype(int)
    total["clients_no_attempt"] = total["collector"].map(no_attempt_counts).fillna(0).astype(int)
    # رنين الصادر فقط (بدون السكربت وبدون الوارد): مجموع الثواني وعدد المكالمات
    _o = matched[matched["kind"] == "out"].drop_duplicates(["call_id", "collector"])
    _og = _o.groupby("collector").agg(out_ring=("ring", "sum"),
                                      out_n=("call_id", "size"))
    total["out_ring"] = total["collector"].map(_og["out_ring"]).fillna(0).astype(int)
    total["out_n"] = total["collector"].map(_og["out_n"]).fillna(0).astype(int)
    total["in_n"] = total["collector"].map(_in_ct).fillna(0).astype(int)

    for df in (daily, total):
        for col in ["attempts", "answered", "unanswered", "ring", "talk", "total",
                    "clients_contacted", "clients_answered", "clients_no_numbers",
                    "activity_rows", "clients_in_activity"]:
            if col in df.columns:
                df[col] = df[col].fillna(0).astype(int)
        df["clients_not_answered"] = df["clients_contacted"] - df["clients_answered"]
        for col in ["ring", "talk", "total"]:
            df[col + "_hms"] = df[col].map(_fmt_hms)
    total["avg_total_per_day_hms"] = [
        _fmt_hms(t / d) if d else "0:00:00"
        for t, d in zip(total["total"], total["active_days"])]
    daily = daily.sort_values(["collector", "date"]).reset_index(drop=True)
    total = total.sort_values("total", ascending=False).reset_index(drop=True)
    info["cd"] = cd
    return daily, total, info


AR = {
    "collector": "المحصّل", "date": "اليوم", "attempts": "عدد المحاولات",
    "answered": "تم الرد", "unanswered": "لم يتم الرد",
    "total_hms": "الوقت الكلي (رنين + مكالمة)", "ring_hms": "وقت الرنين",
    "talk_hms": "وقت المكالمة", "clients_contacted": "العملاء المتصل بهم (مرة لكل عميل)",
    "clients_answered": "عملاء ردّوا", "clients_not_answered": "عملاء لم يردّوا",
    "clients_no_numbers": "عملاء بدون أرقام تواصل", "activity_rows": "صفوف النشاط",
    "active_days": "أيام العمل", "avg_total_per_day_hms": "متوسط الوقت الكلي/يوم",
    "clients_in_activity": "عملاء في النشاط",
    "clients_no_attempt": "عملاء في النشاط بدون محاولة اتصال",
}
DAILY_COLS = ["collector", "date", "total_hms", "ring_hms", "talk_hms", "attempts",
              "answered", "unanswered", "clients_contacted", "clients_answered",
              "clients_not_answered", "clients_no_numbers", "activity_rows"]
TOTAL_COLS = ["collector", "active_days", "total_hms", "avg_total_per_day_hms",
              "ring_hms", "talk_hms", "attempts", "answered", "unanswered",
              "clients_contacted", "clients_answered", "clients_not_answered",
              "clients_in_activity", "clients_no_attempt", "clients_no_numbers"]

# أسماء الأعمدة على الشاشة فقط (ملفات الإكسل بتفضل بأسمائها في AR)
AR_SCREEN = dict(AR)
AR_SCREEN["clients_answered"] = "عملاء تم الرد"
AR_SCREEN["clients_not_answered"] = "عملاء لم يتم الرد"


def short_name(n):
    return str(n).split(" II ")[-1].strip()


def build_collectors_workbook(daily, total, info):
    """ملف إكسل منسّق للمشاركة: ملخص الفترة + يوم بيوم."""
    out = io.BytesIO()
    d = daily.copy()
    t = total.copy()
    # الأسماء زي ما هي في النشاط بالظبط (للـ VLOOKUP)
    d["date"] = d["date"].astype(str)
    with pd.ExcelWriter(out, engine="xlsxwriter") as w:
        wb = w.book
        hdr = wb.add_format({"bold": True, "bg_color": "#1F4E78",
                             "font_color": "white", "align": "center",
                             "valign": "vcenter", "text_wrap": True, "border": 1})
        cell = wb.add_format({"align": "center", "border": 1})
        name = wb.add_format({"bold": True, "border": 1, "align": "right"})
        key = wb.add_format({"bold": True, "bg_color": "#FFF2CC",
                             "align": "center", "border": 1})
        for sheet, df, cols in (("ملخص الفترة", t, TOTAL_COLS),
                                ("يوم بيوم", d, DAILY_COLS)):
            out_df = df[cols].rename(columns=AR)
            out_df.to_excel(w, sheet_name=sheet, index=False)
            ws = w.sheets[sheet]
            ws.right_to_left()
            ws.freeze_panes(1, 1)
            ws.set_row(0, 36)
            for i, h in enumerate(out_df.columns):
                ws.write(0, i, h, hdr)
                ws.set_column(i, i, 24 if i == 0 else 16)
            for r, row in enumerate(out_df.itertuples(index=False), start=1):
                for i, v in enumerate(row):
                    f = name if i == 0 else (key if "الوقت الكلي" in out_df.columns[i] else cell)
                    ws.write(r, i, v, f)
            ws.autofilter(0, 0, len(out_df), len(out_df.columns) - 1)
    return out.getvalue()



# ======================================================================
# مجمع المحصّلين + جدول الفترات (قالب الفترة الأولى / الثانية)
# ======================================================================
COVER_DENOM = 150      # نسبة التغطية = عملاء التواصل الفعلي ÷ 150
SUCCESS_DENOM = 70     # نسبة الناجحة = الناجحة ÷ 70
BREAK_MIN = 45         # البريك المخصوم من الوقت المهدر
GAP_FREE_MIN = 7       # كل فجوة بين متابعتين تُخصم منها 7 دقائق
PERIOD_SPLIT_HOUR = 13  # قبل 1:00 م = الفترة الأولى، من 1:00 = الثانية
AR_DAYS = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"]


def build_collector_summary(enriched):
    """مجمع لكل محصّل (الاسم زي ما هو في النشاط): الافادات، العملاء،
    الناجحة (فارغة)، ردّوا، لم يردّوا، بدون محاولة. العميل يُحسب مرة لكل محصّل."""
    e = enriched.copy()
    e["_client"] = e["Debtor"].map(client_id)
    e["_att"] = e[COL_ATTEMPT] == "فيه محاولة اتصال"
    e["_ans"] = e[COL_REPLY] == "تم الرد"
    e["_noatt_row"] = e[COL_NOATT] == "بدون محاولة اتصال"
    rows = []
    for name, g in e.groupby(COLLECTOR_COL, sort=True):
        cl = g.groupby("_client").agg(att=("_att", "any"), ans=("_ans", "any"))
        rows.append({
            "اسم المحصل": name,
            "عدد الافادات": len(g),
            "عدد العملاء": len(cl),
            "المكالمات الناجحة": None,
            "عملاء ردّوا": int(cl["ans"].sum()),
            "عملاء لم يردّوا": int((cl["att"] & ~cl["ans"]).sum()),
            "عملاء بدون محاولة": int((~cl["att"]).sum()),
            "افادات بدون محاولة اتصال": int(g["_noatt_row"].sum()),
        })
    df = pd.DataFrame(rows)
    if len(df):
        tot = {"اسم المحصل": "Grand Total"}
        for c in df.columns[1:]:
            tot[c] = None if c == "المكالمات الناجحة" else int(df[c].sum())
        df = pd.concat([df, pd.DataFrame([tot])], ignore_index=True)
    return df


def _wasted_minutes(times):
    """الوقت المهدر ليوم واحد لمحصّل: لكل فجوة بين متابعتين نخصم 7 دقائق
    (لا تقل عن صفر)، نجمع، ثم نخصم البريك 45 دقيقة (لا يقل عن صفر)."""
    ts = sorted(times)
    tot = 0.0
    for a, b in zip(ts, ts[1:]):
        tot += max((b - a).total_seconds() / 60.0 - GAP_FREE_MIN, 0)
    return max(round(tot - BREAK_MIN, 10), 0)


def _min_to_hm(m):
    m = int(round(m))
    return "%d:%02d" % (m // 60, m % 60)


def period_table_data(cleaned, act, num2clients):
    """يرجع dict: day -> DataFrame (صف لكل محصّل) بكل أعمدة جدول اليوم والفترتين."""
    daily, total, info = collector_performance(cleaned, act, num2clients)
    a = act.copy()
    a["_ts"] = pd.to_datetime(a["Created on"])
    a["date"] = a["_ts"].dt.date
    a["client"] = a["Debtor"].map(client_id)
    a["collector"] = a[COLLECTOR_COL]
    a["period"] = (a["_ts"].dt.hour >= PERIOD_SPLIT_HOUR).map({False: 1, True: 2})
    dd = daily.set_index(["collector", "date"])
    out = {}
    for day, gd in a.groupby("date"):
        rows = []
        for coll, g in gd.groupby("collector", sort=True):
            p1 = g[g["period"] == 1]["client"].nunique()
            p2 = g[g["period"] == 2]["client"].nunique()
            cov_day = g["client"].nunique()  # عملاء مميزون في اليوم كله
            first, last = g["_ts"].min(), g["_ts"].max()
            work_h = (last - first).total_seconds() / 3600.0
            key = (coll, day)
            d = dd.loc[key] if key in dd.index else None

            def v(col):
                return int(d[col]) if d is not None and pd.notna(d[col]) else 0
            wasted = _wasted_minutes(g["_ts"].tolist())
            rows.append({
                "collector": coll, "p1": p1, "p2": p2, "cov_day": cov_day,
                "attempts": v("attempts"), "contacted": v("clients_contacted"),
                "answered": v("clients_answered"),
                "talk": v("talk"), "total": v("total"),
                "first": first, "last": last,
                "work_secs": int((last - first).total_seconds()),
                "wasted_min": wasted,
                "waste_rate": (wasted / (work_h * 60.0)) if work_h > 0 else 0.0,
            })
        df = pd.DataFrame(rows)
        # افادات بدون محاولة اتصال لكل محصّل في اليوم
        out[day] = df
    return out


def build_periods_workbook(cleaned, act, num2clients, enriched, days=None):
    """ملف Excel بشيت لكل يوم بنفس شكل قالب (مجمع اليوم / الفترة الأولى /
    الفترة الثانية). المكالمات الناجحة تُترك فارغة."""
    data = period_table_data(cleaned, act, num2clients)
    e = enriched.copy()
    e["_date"] = pd.to_datetime(e["Created on"]).dt.date
    e["_noatt_row"] = e[COL_NOATT] == "بدون محاولة اتصال"
    noatt = e.groupby([COLLECTOR_COL, "_date"])["_noatt_row"].sum()
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as w:
        wb = w.book
        # ألوان القالب بالضبط: الأزرق الفاتح = theme4 tint0.4 (9DC3E6)،
        # الغامق = theme8 tint-0.5 (223962)، خلايا "#" = theme2 (E7E6E6) بخط أسود
        LIGHT, DARK, HASH = "#9DC3E6", "#223962", "#E7E6E6"
        TF = '[$-409]h:mm\\ AM/PM;@'

        def F(**k):
            d = {"font_name": "Calibri", "font_size": 11, "align": "center",
                 "valign": "vcenter", "border": 1}
            d.update(k)
            return wb.add_format(d)
        top = F(bold=True, font_size=14, bg_color=LIGHT)
        sub = F(bold=True, font_size=14, bg_color=DARK, font_color="#FFFFFF")
        hashf = F(bold=True, font_size=14, bg_color=HASH, text_wrap=True)
        hdr = F(bold=True, bg_color=LIGHT)
        cell = F()
        pct = F(num_format="0%")
        tfmt = F(num_format="[h]:mm:ss")
        hfmt = F(num_format="h:mm;@")
        dtf = F(num_format=TF)
        gt_c = F(bold=True, bg_color=LIGHT)
        gt_c12 = F(bold=True, font_size=12, bg_color=LIGHT)
        gt_t = F(bold=True, bg_color=LIGHT, num_format="[h]:mm:ss")
        gt_h = F(bold=True, bg_color=LIGHT, num_format="h:mm;@")
        gt_p = F(bold=True, bg_color=LIGHT, num_format="0%")
        gt_d = F(bold=True, bg_color=LIGHT, num_format=TF)

        selected = [d for d in sorted(data) if not days or d in days]
        for day in selected:
            df = data[day]
            sname = ("ورقة" if len(selected) == 1
                     else "ورقة %d-%d" % (day.day, day.month))
            ws = wb.add_worksheet(sname)
            w.sheets[sname] = ws
            # أبعاد الأعمدة مطابقة للقالب
            widths = {0: 3, 1: 27.43, 2: 14.14, 3: 14.57, 4: 17, 5: 17.86, 6: 20.43,
                      7: 10.29, 8: 11.14, 9: 20.57, 10: 24.71, 11: 12, 12: 21.14,
                      13: 14.43, 14: 10.86, 15: 14.57, 18: 3, 19: 27.43, 20: 14.14,
                      21: 14.57, 22: 12.43, 25: 3, 26: 27.43, 27: 14.14, 28: 14.57,
                      29: 12.43, 30: 12.71}
            for c, wd_ in widths.items():
                ws.set_column(c, c, wd_)
            ws.set_row(0, 18.75)
            ws.set_row(1, 18.75)
            ws.set_row(2, 15)
            wd = AR_DAYS[day.weekday()]
            first_name = str(df["collector"].iloc[0]).split() if len(df) else []
            grp = (first_name[0] + " ") if first_name else "STC "
            n = len(df)
            gt = 3 + n
            ws.set_row(gt, 18.75)
            # الصف 1: عنوان المجموعة
            ws.merge_range(0, 0, 0, 15, grp, top)
            ws.merge_range(0, 18, 0, 22, grp, top)
            ws.merge_range(0, 25, 0, 30, grp, top)
            # الصف 2
            ws.merge_range(1, 0, 2, 0, "#", hashf)
            ws.merge_range(1, 1, 1, 15, "مجمع اليوم %s %d-%d - الي نهاية الفترة الثانية" % (wd, day.day, day.month), sub)
            ws.merge_range(1, 18, 2, 18, "#", hashf)
            ws.merge_range(1, 19, 1, 22, "الفترة الاولي (من بداية اليوم : 01:00)", sub)
            ws.merge_range(1, 25, 2, 25, "#", hashf)
            ws.merge_range(1, 26, 1, 30, "الفترة الثانية (01:00: الي نهاية اليوم)", sub)
            H1 = ["اسم المحصل", "المكالمات المغطاة", "المكالمات الناجحة", "نسبة تحقيق الناجحة",
                  "عدد محاولات الاتصال ", "عدد عملاء التواصل الفعلي", "عملاء ردّوا", "عملاء لم يردّوا",
                  "افادات بدون محاولة اتصال", "نسبة تحقيق التغطية (الفعلية )", "وقت المكالمات",
                  "الوقت الكلي (رنين + مكالمة)", "عدد ساعات العمل", "الوقت المهدر", "معدل اهدار الوقت"]
            H2 = ["اسم المحصل", "المكالمات المغطاة", "المكالمات الناجحة", "وقت اول متابعة"]
            H3 = ["اسم المحصل", "المكالمات المغطاة", "المكالمات الناجحة", "وقت اول متابعة", "وقت اخر متابعة"]
            for i, h in enumerate(H1):
                ws.write(2, 1 + i, h, hdr)
            for i, h in enumerate(H2):
                ws.write(2, 19 + i, h, hdr)
            for i, h in enumerate(H3):
                ws.write(2, 26 + i, h, hdr)
            r0 = 3
            sums = {c: 0.0 for c in (2, 5, 6, 7, 8, 9, 11, 12, 13, 20, 27)}
            for i, r in enumerate(df.itertuples(index=False)):
                row = r0 + i
                xr = row + 1
                cov = r.p1 + r.p2
                na = int(noatt.get((r.collector, day), 0))
                sums[2] += cov; sums[5] += r.attempts; sums[6] += r.contacted
                sums[7] += r.answered; sums[8] += r.contacted - r.answered
                sums[9] += na; sums[11] += r.talk / 86400.0
                sums[12] += r.total / 86400.0; sums[13] += r.work_secs / 86400.0
                sums[20] += r.p1; sums[27] += r.p2
                ws.write(row, 0, i + 1, cell)
                ws.write(row, 1, r.collector, cell)
                ws.write_number(row, 2, cov, cell)
                ws.write_blank(row, 3, None, cell)
                ws.write_formula(row, 4, '=IF(D%d="","",D%d/%d)' % (xr, xr, SUCCESS_DENOM), pct, "")
                ws.write_number(row, 5, r.attempts, cell)
                ws.write_number(row, 6, r.contacted, cell)
                ws.write_number(row, 7, r.answered, cell)
                ws.write_number(row, 8, r.contacted - r.answered, cell)
                ws.write_number(row, 9, na, cell)
                ws.write_formula(row, 10, "=G%d/%d" % (xr, COVER_DENOM), pct,
                                 r.contacted / COVER_DENOM)
                ws.write_number(row, 11, r.talk / 86400.0, tfmt)
                ws.write_number(row, 12, r.total / 86400.0, tfmt)
                ws.write_number(row, 13, r.work_secs / 86400.0, hfmt)
                ws.write_string(row, 14, _min_to_hm(r.wasted_min), cell)
                ws.write_number(row, 15, r.waste_rate, pct)
                ws.write(row, 18, i + 1, cell)
                ws.write(row, 19, r.collector, cell)
                ws.write_number(row, 20, r.p1, cell)
                ws.write_blank(row, 21, None, cell)
                ws.write_datetime(row, 22, r.first.to_pydatetime(), dtf)
                ws.write(row, 25, i + 1, cell)
                ws.write(row, 26, r.collector, cell)
                ws.write_number(row, 27, r.p2, cell)
                ws.write_blank(row, 28, None, cell)
                ws.write_datetime(row, 29, r.first.to_pydatetime(), dtf)
                ws.write_datetime(row, 30, r.last.to_pydatetime(), dtf)
            a_, b_ = r0 + 1, r0 + n
            def S(col):
                L = chr(ord("A") + col)
                return "=SUM(%s%d:%s%d)" % (L, a_, L, b_)
            ws.write_blank(gt, 0, None, cell)
            ws.write(gt, 1, "Grand Total", gt_c)
            for col in range(2, 16):
                if col in (2, 5, 6, 7, 8, 9):
                    ws.write_formula(gt, col, S(col), gt_c, sums[col])
                elif col in (11, 12):
                    ws.write_formula(gt, col, S(col), gt_t, sums[col])
                else:
                    ws.write_blank(gt, col, None, gt_p if col in (4, 10, 15) else (gt_h if col == 13 else gt_c))
            ws.write_blank(gt, 18, None, cell)
            ws.write(gt, 19, "Grand Total", gt_c)
            ws.write_formula(gt, 20, "=SUM(U%d:U%d)" % (a_, b_), gt_c, sums[20])
            ws.write_blank(gt, 21, None, gt_c)
            ws.write_blank(gt, 22, None, gt_d)
            ws.write_blank(gt, 25, None, cell)
            ws.write(gt, 26, "Grand Total", gt_c)
            ws.write_formula(gt, 27, "=SUM(AB%d:AB%d)" % (a_, b_), gt_c12, sums[27])
            ws.write_blank(gt, 28, None, gt_c12)
            ws.write_blank(gt, 29, None, gt_d)
            ws.write_blank(gt, 30, None, gt_d)
        if not wb.worksheets():
            ws = wb.add_worksheet("جدول")
            ws.write(0, 0, "لا توجد بيانات")
    return out.getvalue()



# ---------- مؤشرات الرسم اليومي ----------
def build_activity_daily_chart(enriched, cleaned):
    """ملخص يومي لمحاولات المكالمات والعملاء في النشاط بلا أي محاولة."""
    if len(cleaned):
        calls = cleaned[cleaned["kind"].isin(["out", "script", "in", "inq"])].copy()
        calls["answered_call"] = (
            (calls["Status"] == "Answered") &
            (calls["kind"] != "script") &
            ((calls["kind"].isin(["out"])) | (calls["talk"] > 0))
        )
        call_daily = calls.groupby("date").agg(
            attempts=("kind", "size"),
            answered=("answered_call", "sum"),
        )
        call_daily["unanswered"] = call_daily["attempts"] - call_daily["answered"]
    else:
        call_daily = pd.DataFrame(columns=["attempts", "answered", "unanswered"])

    if len(enriched):
        activity = enriched.copy()
        activity["date"] = pd.to_datetime(activity["Created on"]).dt.date
        activity["client"] = activity["Debtor"].map(client_id)
        activity["has_attempt"] = activity[COL_ATTEMPT] == "فيه محاولة اتصال"
        client_day = activity.groupby(["date", "client"]).agg(
            has_attempt=("has_attempt", "any")).reset_index()
        no_attempt = (~client_day["has_attempt"]).groupby(client_day["date"]).sum()
        call_daily["clients_no_attempt"] = no_attempt
    else:
        call_daily["clients_no_attempt"] = 0
    call_daily = call_daily.fillna(0).astype(int).sort_index()
    call_daily.index = call_daily.index.astype(str)
    call_daily.index.name = "اليوم"
    return call_daily.rename(columns={
        "attempts": "إجمالي المحاولات (صادر ووارد)",
        "answered": "تم الرد",
        "unanswered": "لم يتم الرد",
        "clients_no_attempt": "عملاء في النشاط بدون محاولة",
    })


# ---------- واجهة Streamlit ----------

# ======================================================================
# قسم العرض: لوحة بيضاء بألوان أزرق (بدون أي تعديل على الحسابات فوق)
# ======================================================================
import base64
import html

import altair as alt
import streamlit as st


BLUES = ["#0B2E59", "#1F4E79", "#2E75B6", "#5B9BD5", "#9DC3E6", "#DEEBF7"]
INK = "#0B2E59"
MUTED = "#5B7A99"
GRID = "#EAF2FB"
LOGO_NAMES = ("ejada_logo.png", "ejada_logo.jpg", "ejada_logo.jpeg")

# أعمدة إدخال Streamlit: width="stretch" في النسخ الحديثة، والقديم use_container_width
_SS_VER = tuple(int(p) for p in st.__version__.split(".")[:2] if p.isdigit())
if _SS_VER >= (1, 49):
    WIDE = {"width": "stretch"}
else:  # pragma: no cover
    WIDE = {"use_container_width": True}

DASH_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700&display=swap');
html, body, [class*="css"], .stApp { font-family:'Cairo','Segoe UI',sans-serif; direction:rtl; }
.stApp { background:#FFFFFF; }
[data-testid="stElementToolbarButton"]:has(button[aria-label="Show data"]), [data-testid="stElementToolbar"] button[aria-label="Show data"], [data-testid="stElementToolbar"] button[title="Show data"] { display:none !important; }
.block-container { padding-top:4.4rem; padding-bottom:2rem; max-width:1500px; }
header[data-testid="stHeader"] { background:#FFFFFF; }
h1, h2, h3, h4, h5, p, label { text-align:right; }
h2, h3, h4 { color:#0B2E59 !important; font-weight:700 !important; }
.hdr { display:flex; flex-direction:row; direction:rtl; align-items:center; gap:22px;
       padding:2px 0 14px; border-bottom:2px solid #DEEBF7; margin-bottom:16px; }
.hdr img { height:124px; width:auto; max-width:240px; object-fit:contain; }
.hdr-ph { height:88px; width:120px; border:1px dashed #9DC3E6; border-radius:12px;
          color:#5B7A99; display:flex; align-items:center; justify-content:center; font-size:.8rem; }
.hdr-t { font-size:1.7rem; font-weight:700; color:#0B2E59; line-height:1.35; }
.hdr-s { font-size:.92rem; color:#5B7A99; margin-top:4px; }
.kpis { display:flex; flex-wrap:wrap; gap:12px; margin:6px 0 20px; }
.kpi { flex:1 1 138px; background:#F7FBFF; border:1px solid #DEEBF7; border-top:4px solid #2E75B6;
       border-radius:14px; padding:12px 14px; }
.kpi-v { font-size:1.4rem; font-weight:700; color:#0B2E59; line-height:1.2; }
.kpi-l { font-size:.8rem; color:#5B7A99; margin-top:3px; }
.kpi-n { font-size:.66rem; color:#8A9BB0; margin-top:4px; }
.sec { font-size:1.1rem; font-weight:700; color:#0B2E59; margin:20px 0 8px;
       direction:rtl; text-align:right !important; width:100%;
       border-right:5px solid #2E75B6; padding-right:10px; }
.stbl-w { overflow-x:auto; direction:rtl; border:1px solid #DEEBF7; border-radius:12px; }
.stbl { border-collapse:collapse; width:100%; font-size:.85rem; }
.stbl th { background:#F7FBFF; color:#0B2E59; padding:8px 10px; text-align:center; border-bottom:2px solid #DEEBF7; white-space:nowrap; }
.stbl td { padding:7px 10px; text-align:center; color:#0B2E59; border-bottom:1px solid #EAF2FB; white-space:nowrap; }
.note { font-size:.8rem; color:#5B7A99; margin:-4px 0 10px; }
[data-testid="stFileUploader"] section { background:#F7FBFF; border:1.5px dashed #9DC3E6;
       border-radius:12px; padding:8px; }
[data-testid="stFileUploader"] label p { color:#1F4E79; font-weight:600; font-size:.88rem; }
[data-testid="stVegaLiteChart"] { background:#FFFFFF; border:1px solid #DEEBF7;
       border-radius:14px; box-shadow:0 2px 8px rgba(11,46,89,.05); direction:ltr; }
[data-testid="stVegaLiteChart"] svg text { direction:ltr; unicode-bidi:plaintext; }
.stDownloadButton > button { background:#1F4E79; color:#fff; border:0; border-radius:10px; font-weight:600; }
.stDownloadButton > button:hover { background:#2E75B6; color:#fff; }
[data-testid="stDataFrame"] { border:1px solid #DEEBF7; border-radius:12px; }
[data-testid="stExpander"] details { border:1px solid #DEEBF7; border-radius:12px; background:#FFFFFF; }
[data-testid="stExpander"] summary { font-weight:600; color:#1F4E79; }
.ok { color:#1E7B34; font-weight:700; font-size:.8rem; margin-top:4px; text-align:right; }
.bad { color:#A5281B; font-weight:700; font-size:.8rem; margin-top:4px; text-align:right; }
.vbox { background:#FFF9F8; border:1px solid #F3C6C6; border-right:5px solid #C0392B;
        border-radius:12px; padding:12px 14px; margin:12px 0 14px; }
.vtitle { font-weight:700; color:#A5281B; font-size:.98rem; margin-bottom:6px; }
.vline { color:#0B2E59; font-size:.88rem; margin:4px 0; line-height:1.6; }
.vsub { font-weight:700; color:#1F4E79; font-size:.9rem; margin:12px 0 6px;
        border-right:4px solid #9DC3E6; padding-right:8px; }
.vgrid { display:flex; flex-wrap:wrap; gap:7px; margin:2px 0 2px; }
.vcell { background:#FFFFFF; border:1px solid #DEEBF7; border-radius:10px;
        padding:5px 9px; min-width:0; max-width:100%; }
.vcol { display:block; font-size:.76rem; font-weight:700; color:#1F4E79; }
.vex { display:block; font-size:.74rem; color:#5B7A99; direction:ltr;
        text-align:right; margin-top:2px; word-break:break-word; }
.vhint { font-size:.76rem; color:#5B7A99; margin-top:6px; line-height:1.7; }
.vtech { font-size:.68rem; color:#9AA9B8; direction:ltr; text-align:left;
        margin-top:6px; word-break:break-word; }
@media (max-width: 640px) {
  .block-container { padding-top:4.8rem !important; }
  .hdr { gap:12px; }
  .hdr img { height:92px; }
  .hdr-t { font-size:1.32rem; }
}
</style>
"""


# ---------- تنسيقات مساعدة ----------
def _pct(v):
    return "—" if pd.isna(v) else "%.0f%%" % (v * 100)


def _mmss(sec):
    if pd.isna(sec):
        return "—"
    sec = int(round(sec))
    return "%d:%02d" % (sec // 60, sec % 60)


def _num(v):
    return "—" if pd.isna(v) else "{:,}".format(int(round(v)))


# ---------- جدول مؤشرات المحصّلين (كله مبني على مخرجات نفس الحسابات) ----------
APP_VER = "v19d"


def ensure_cols(t):
    """يضمن وجود كل الأعمدة اللي الرسوم بتستخدمها: أي عمود ناقص (مثلاً من نتيجة
    قديمة محفوظة في الكاش) بيتعمل من الأعمدة الموجودة أو بصفر، فاللوحة متقعش."""
    t = t.copy()
    for c in ("out_n", "in_n", "out_ring", "attempts", "answered", "unanswered",
              "clients_contacted", "clients_answered", "clients_not_answered",
              "clients_in_activity", "clients_no_attempt", "talk", "covered", "cov_c", "cov_days", "total",
              "period_days", "activity_rows", "افادات بدون محاولة اتصال"):
        if c not in t.columns:
            t[c] = 0
    t["io_total"] = t["out_n"] + t["in_n"]
    nan = float("nan")
    if "apc" not in t.columns:
        t["apc"] = [(a / c) if c else nan for a, c in
                    zip(t["attempts"], t["clients_contacted"])]
    if "apc_str" not in t.columns:
        t["apc_str"] = t["apc"].map(lambda v: "—" if pd.isna(v) else "%.1f" % v)
    if "adc" not in t.columns:
        t["adc"] = [(k / c) if c else nan for k, c in
                    zip(t["talk"], t["clients_contacted"])]
    if "adc_str" not in t.columns:
        t["adc_str"] = t["adc"].map(_mmss)
    if "out_ring_hms" not in t.columns:
        t["out_ring_hms"] = t["out_ring"].map(lambda v: _fmt_hms(int(v)))
    if "covered_str" not in t.columns:
        t["covered_str"] = t["cov_c"].map(_num)
    if "cov_avg_str" not in t.columns:
        t["cov_avg_str"] = [("%.1f" % (c / d)) if d > 0 else "—"
                            for c, d in zip(t["cov_c"], t["cov_days"])]
    for c in ("talk_hms", "work_hms", "ring_hms", "total_hms"):
        if c not in t.columns:
            t[c] = "—"
    return t


def metrics_table(daily, total, pdata, summary):
    """صف لكل محصّل بكل الأرقام اللي الرسوم بتستخدمها.
    كل القيم مأخوذة كما هي من collector_performance / period_table_data /
    build_collector_summary بدون أي إعادة حساب للتعريفات."""
    t = total.copy()
    t["name"] = t["collector"].map(short_name)
    if t["name"].duplicated().any():
        t["name"] = t["collector"].astype(str)

    rows = []
    for day, d in pdata.items():
        for r in d.itertuples(index=False):
            rows.append({"collector": r.collector, "date": day,
                         "wasted_min": float(r.wasted_min),
                         "work_secs": float(r.work_secs),
                         "covered": int(r.cov_day),
                         "cov_c": int(r.contacted)})
    if rows:
        w = pd.DataFrame(rows)
        g = w.groupby("collector").agg(
            wasted_min=("wasted_min", "sum"),
            work_secs=("work_secs", "sum"),
            covered=("covered", "sum"),
            cov_c=("cov_c", "sum"),
            period_days=("date", "nunique")).reset_index()
        t = t.merge(g, on="collector", how="left")
    # التغطية: نفس عمود العملاء المتصل بهم اليومي (clients_contacted في daily)
    dd_ = daily.copy()
    dd_["_c"] = pd.to_numeric(dd_["clients_contacted"], errors="coerce").fillna(0)
    dd_["_a"] = pd.to_numeric(dd_["activity_rows"], errors="coerce").fillna(0)
    gg_ = dd_[(dd_["_c"] > 0) | (dd_["_a"] > 0)].groupby("collector").agg(
        cov_c2=("_c", "sum"), cov_days=("date", "nunique")).reset_index()
    t = t.merge(gg_, on="collector", how="left")
    if "cov_c" in t.columns:
        t = t.drop(columns=["cov_c"])
    t["cov_c"] = t["cov_c2"]
    t = t.drop(columns=["cov_c2"])
    for c in ("wasted_min", "work_secs", "covered", "cov_c", "cov_days", "period_days"):
        if c not in t.columns:
            t[c] = 0
        t[c] = pd.to_numeric(t[c], errors="coerce").fillna(0)

    if summary is not None and len(summary):
        s = summary[summary["اسم المحصل"] != "Grand Total"][
            ["اسم المحصل", "عدد الافادات", "افادات بدون محاولة اتصال"]].rename(
            columns={"عدد الافادات": "activity_rows"})
        t = t.merge(s, left_on="collector", right_on="اسم المحصل", how="left")
        t = t.drop(columns=["اسم المحصل"])
    for c in ("افادات بدون محاولة اتصال", "activity_rows"):
        if c not in t.columns:
            t[c] = 0
        t[c] = pd.to_numeric(t[c], errors="coerce").fillna(0).astype(int)

    # مؤشرات مشتقة: قسمة أرقام موجودة أصلاً (بدون تغيير أي تعريف)
    t["avg_ring"] = [
        (r / n) if n else float("nan")
        for r, n in zip(t["out_ring"], t["out_n"])]
    t["out_ring_hms"] = t["out_ring"].map(lambda v: _fmt_hms(int(v)))
    t["apc"] = [(a / c) if c else float("nan")
                for a, c in zip(t["attempts"], t["clients_contacted"])]
    t["apc_str"] = t["apc"].map(lambda v: "—" if pd.isna(v) else "%.1f" % v)
    t["adc"] = [(tk / c) if c else float("nan")
                for tk, c in zip(t["talk"], t["clients_contacted"])]
    t["adc_str"] = t["adc"].map(_mmss)
    t["io_total"] = t["out_n"] + t["in_n"]
    t["calls_per_hour"] = [
        (a / (w / 3600.0)) if w > 0 else float("nan")
        for a, w in zip(t["attempts"], t["work_secs"])]
    t["coverage_pct"] = [
        (c / (COVER_DENOM * d)) if d > 0 else float("nan")
        for c, d in zip(t["cov_c"], t["cov_days"])]
    t["waste_rate"] = [
        (w / (s / 60.0)) if s > 0 else float("nan")
        for w, s in zip(t["wasted_min"], t["work_secs"])]
    t["answer_rate"] = [
        (a / n) if n else float("nan")
        for a, n in zip(t["answered"], t["attempts"])]

    # نصوص جاهزة للعرض (التلميحات والملصقات)
    t["wasted_hms"] = t["wasted_min"].map(_min_to_hm)
    t["work_hms"] = t["work_secs"].map(lambda v: _fmt_hms(int(v)))
    t["avg_ring_str"] = t["avg_ring"].map(_mmss)
    t["waste_str"] = t["waste_rate"].map(_pct)
    t["coverage_str"] = t["coverage_pct"].map(_pct)
    t["cov_avg_str"] = [("%.1f" % (c / d)) if d > 0 else "—"
                        for c, d in zip(t["cov_c"], t["cov_days"])]
    t["covered_str"] = t["cov_c"].map(_num)
    t["cph_str"] = t["calls_per_hour"].map(
        lambda v: "—" if pd.isna(v) else "%.1f" % v)
    t["answer_str"] = t["answer_rate"].map(_pct)
    t["clients_ratio"] = [
        "%s من %s" % (_num(a), _num(c)) for a, c in
        zip(t["clients_answered"], t["clients_contacted"])]
    return ensure_cols(t)


def trend_data(pdata):
    """نسبة التغطية اليومية لكل محصّل = (الفترة الأولى + الثانية) ÷ 150."""
    rows = []
    for day, d in sorted(pdata.items()):
        for r in d.itertuples(index=False):
            rows.append({"date": str(day), "name": short_name(r.collector),
                         "pct": r.cov_day / float(COVER_DENOM),
                         "p1": int(r.p1), "p2": int(r.p2)})
    return pd.DataFrame(rows, columns=["date", "name", "pct", "p1", "p2"])


# ---------- إعدادات الرسم ----------
def _finish(chart, title, height=330):
    return (chart
            .properties(height=height,
                        padding={"top": 12, "left": 6, "right": 6, "bottom": 6},
                        title=alt.TitleParams(text=title, anchor="middle",
                                              fontSize=17, fontWeight="bold",
                                              color=INK, font="Cairo",
                                              offset=14))
            .configure(background="#FFFFFF", font="Cairo")
            .configure_view(strokeOpacity=0)
            .configure_axis(labelFont="Cairo", titleFont="Cairo",
                            labelFontSize=10, titleFontSize=10,
                            labelColor=MUTED, titleColor=MUTED,
                            gridColor=GRID, domainColor="#DEEBF7",
                            tickColor="#DEEBF7", labelPadding=3, titlePadding=6)
            .configure_legend(labelFont="Cairo", titleFont="Cairo",
                              labelFontSize=11, titleFontSize=11,
                              orient="top", direction="horizontal",
                              labelColor=INK, symbolSize=90))


def _empty(title, height=330):
    df = pd.DataFrame({"x": [0], "y": [0], "t": ["لا توجد بيانات للعرض"]})
    return _finish(alt.Chart(df).mark_text(fontSize=13, color=MUTED).encode(
        x=alt.X("x:Q", axis=None), y=alt.Y("y:Q", axis=None), text="t:N"),
        title, height)


def _short_name(n, limit=19):
    s = str(n)
    return s if len(s) <= limit else s[:limit - 1] + "…"


def ranked_bars(df, title, series=None, value_col=None, label_fn=None,
                tips=(), name_col="name", height=330, sort_field=None,
                sort_order="descending", right=1.16, seg_labels=False,
                target=None, target_label="", bar_size=None):
    """أعمدة أفقية مرتّبة، واسم المحصّل جوه مساحة الرسم على الشمال
    (من غير محور رأسي، فالأسماء بتبان على أي عرض شاشة)."""
    d = df.copy()
    d["_nm"] = d[name_col].map(_short_name)
    if series:
        d["_tot"] = sum(d[c].fillna(0) for c, _l, _c in series)
    else:
        d["_tot"] = d[value_col].fillna(0)
    d["_val"] = d["_tot"] if not series else d["_tot"]
    d = d[d["_tot"].notna()]
    if not len(d):
        return _empty(title, height)
    vmax = float(d["_tot"].max()) or 1.0
    dmin, dmax = 0.0, right * vmax
    if target is not None:
        dmax = max(dmax, target * 1.35)
    sf = sort_field or "_tot"
    y = alt.Y("%s:N" % name_col, title=None,
              sort=alt.SortField(field=sf, order=sort_order),
              axis=alt.Axis(ticks=False, domain=False, labelLimit=170,
                            labelFontSize=11, labelPadding=5, labelColor=INK))
    x = alt.X("_val:Q", title=None, scale=alt.Scale(domain=[dmin, dmax]),
              axis=None)
    tip = [alt.Tooltip("%s:N" % name_col, title="المحصّل")]
    for f, lbl in tips:
        tip.append(alt.Tooltip("%s:N" % f, title=lbl))

    if series:
        frames = []
        for i, (col, lbl, _c) in enumerate(series):
            f = d[[name_col, col]].rename(columns={col: "_val"})
            for tf, _tl in tips:
                if tf not in f.columns:
                    f[tf] = d[tf].values
            f["_ser"] = lbl
            f["_ord"] = i
            frames.append(f)
        long = pd.concat(frames, ignore_index=True)
        long["_val"] = long["_val"].fillna(0)
        long["_lab"] = long["_val"].map(_num)
        long["_mid"] = long["_val"] / 2.0
        if seg_labels:
            for _nm_, _g in long.groupby(name_col):
                _g = _g.sort_values("_ord")
                _cum = _g["_val"].cumsum() - _g["_val"]
                long.loc[_g.index, "_mid"] = _cum + _g["_val"] / 2.0
        bars = alt.Chart(long).mark_bar(**({"size": bar_size} if bar_size else {})).encode(
            y=y, x=x, order=alt.Order("_ord:Q"),
            color=alt.Color("_ser:N", title=None,
                            scale=alt.Scale(domain=[s[1] for s in series],
                                            range=[s[2] for s in series])),
            tooltip=tip)
        if seg_labels:
            segtxt = alt.Chart(long[long["_val"] > 0]).mark_text(
                align="center", fontSize=10.5, fontWeight="bold").encode(
                y=y, x=alt.X("_mid:Q"), text=alt.Text("_lab:N"),
                color=alt.condition(alt.datum._ord == 0, alt.value("#FFFFFF"),
                                    alt.value("#0B2E59")))
    else:
        bars = alt.Chart(d).mark_bar(color=BLUES[2], **({"size": bar_size} if bar_size else {})).encode(
            y=y, x=x, tooltip=tip)

    layers = [bars]
    if target is not None:
        _td = pd.DataFrame({"x": [target], "t": [target_label]})
        layers.append(alt.Chart(_td).mark_rule(
            color="#C0392B", strokeDash=[6, 4], strokeWidth=2).encode(
            x=alt.X("x:Q")))
        layers.append(alt.Chart(_td).mark_text(
            align="left", dx=5, dy=-4, fontSize=11, color="#C0392B",
            baseline="top").encode(x=alt.X("x:Q"), y=alt.value(2),
                                   text=alt.Text("t:N")))
    if series and seg_labels:
        layers.append(segtxt)
    if label_fn is not None:
        d["_lab"] = [label_fn(r) for _, r in d.iterrows()]
        layers.append(alt.Chart(d).mark_text(
            align="left", dx=4, fontSize=10, color=INK).encode(
            y=y, x=alt.X("_tot:Q"), text=alt.Text("_lab:N")))
    return _finish(alt.layer(*layers), title, height)


def daily_frame(enriched, cleaned):
    """ملخص يوم بيوم (نفس build_activity_daily_chart في الأداة الأساسية)."""
    raw = build_activity_daily_chart(enriched, cleaned)
    if not len(raw):
        return pd.DataFrame(columns=["name", "attempts", "answered",
                                     "unanswered", "clients_no_attempt"])
    out = raw.reset_index().rename(columns={"اليوم": "day"})
    out["name"] = [str(x) for x in out["day"]]
    out = out.rename(columns={"إجمالي المحاولات (صادر ووارد)": "attempts",
                              "تم الرد": "answered", "لم يتم الرد": "unanswered",
                              "عملاء في النشاط بدون محاولة": "clients_no_attempt"})
    out["attempts_str"] = out["attempts"].map(lambda v: "{:,.0f}".format(v))
    return out


# ---------- الفرق / Team Leader ----------
TEAM_COL = "Team"
ALL_TEAMS = "كل الفرق"
ALL_SECTIONS = "كل الأقسام"
SECTIONS = ['تغطية العملاء وحالة الرد', 'إهدار الوقت وعدد المحاولات', 'وقت الرنين ووقت المكالمات', 'التغطية اليومية وسرعة الاتصال', 'المحاولات يوم بيوم', 'ملخص الفترة بالأرقام']


def team_series(act):
    """قيمة الفريق لكل صف من عمود Team نفسه (مفيش استنتاج من اسم المحصّل)."""
    if TEAM_COL not in act.columns:
        return pd.Series([""] * len(act), index=act.index), "none"
    ser = act[TEAM_COL].astype(str).str.strip()
    ser = ser.where(~ser.str.lower().isin(["", "nan", "none", "nat"]), "")
    return ser, "column"


def team_options(act):
    """(قائمة الفرق, عدد الصفوف بدون فريق, مصدر الفريق)."""
    ser, src = team_series(act)
    if src == "none":
        return [], 0, src
    vals = sorted(v for v in pd.unique(ser) if isinstance(v, str) and v)
    blank = int((ser == "").sum())
    return vals, blank, src


def filter_team(act, team):
    """صفوف الفريق المختار فقط. "كل الفرق" = الشيت كله (بما فيه صفوف بدون فريق)."""
    if not team or team == ALL_TEAMS:
        return act
    ser, _ = team_series(act)
    return act[ser == team].reset_index(drop=True)


def team_info(act, team):
    """(عدد المحصّلين, نص وصفي) للفريق المختار."""
    if not team or team == ALL_TEAMS:
        return 0, ""
    sub = filter_team(act, team)
    n = int(sub[COLLECTOR_COL].nunique()) if COLLECTOR_COL in sub.columns else 0
    return n, "%s · %d محصّل" % (team, n)


# ---------- الرأس والمؤشرات ----------
def _logo_uri():
    here = Path(__file__).parent
    for n in LOGO_NAMES:
        p = here / n
        if p.exists():
            try:
                b = base64.b64encode(p.read_bytes()).decode("ascii")
                mime = "image/png" if p.suffix.lower() == ".png" else "image/jpeg"
                return "data:%s;base64,%s" % (mime, b)
            except Exception:
                return None
    return None


def header_html(team_label=None):
    uri = _logo_uri()
    logo = ('<img src="%s" alt="Ejada"/>' % uri) if uri else \
        '<div class="hdr-ph">شعار الشركة</div>'
    sub = "لوحة مقارنة أداء المحصّلين · النشاط والمكالمات"
    if team_label:
        sub = "الفريق المختار: %s" % team_label
    return (
        '<div class="hdr">%s'
        '<div class="hdr-txt">'
        '<div class="hdr-t">نظام متابعة مكالمات المحصلين</div>'
        '<div class="hdr-s">%s</div>'
        '</div></div>' % (logo, sub))


def kpi_html(t):
    wm = float(t["wasted_min"].sum())
    ws = float(t["work_secs"].sum())
    rate = (wm / (ws / 60.0)) if ws > 0 else float("nan")
    items = [
        ("عدد المحصّلين", "{:,}".format(len(t))),
        ("إجمالي المحاولات (صادر ووارد)", _num(t["attempts"].sum())),
        ("العملاء المتصل بهم (مجموع المحصّلين)", _num(t["clients_contacted"].sum())),
        ("عملاء تم الرد (مجموع المحصّلين)", _num(t["clients_answered"].sum())),
        ("عملاء لم يتم الرد (مجموع المحصّلين)", _num(t["clients_not_answered"].sum())),
        ("وقت المكالمات", _fmt_hms(int(t["talk"].sum()))),
        ("الوقت المهدر", _min_to_hm(t["wasted_min"].sum())),
        ("معدل إهدار الوقت (كل المحصّلين)", _pct(rate),
         "الوقت المهدر ÷ وقت ساعات العمل"),
    ]
    cards = "".join('<div class="kpi"><div class="kpi-v">%s</div>'
                    '<div class="kpi-l">%s</div>%s</div>'
                    % (it[1], it[0],
                       ('<div class="kpi-n">%s</div>' % it[2]) if len(it) > 2 else "")
                    for it in items)
    return '<div class="kpis">%s</div>' % cards


def dual_bars(df, title, series, tips=(), sort_col=None, name_col="name",
              height=None):
    """عمودين جنب بعض لكل محصّل، والرقم على كل عمود."""
    d = df.copy()
    d["_nm"] = d[name_col].map(_short_name)
    cols = [c for c, _l, _k in series]
    for c in cols:
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0)
    n = len(d)
    height = height or max(330, 44 * n + 30)
    if not n:
        return _empty(title, height)
    vmax = float(d[cols].max().max()) or 1.0
    sf = sort_col or cols[0]
    order = d.sort_values(sf, ascending=False, kind="stable")[name_col].tolist()
    y = alt.Y("%s:N" % name_col, title=None, axis=None, sort=order)
    x = alt.X("_val:Q", title=None, axis=None,
              scale=alt.Scale(domain=[-0.62 * vmax, 1.2 * vmax]))
    frames = []
    for col, lbl, _k in series:
        f = d[[name_col, "_nm", sf] + [c for c, _ in tips]].copy() \
            if sf not in [name_col, "_nm"] else d[[name_col, "_nm"]].copy()
        f = f.loc[:, ~f.columns.duplicated()]
        f["_val"] = d[col].values
        f["_ser"] = lbl
        f["_lab"] = d[col].map(_num).values
        frames.append(f)
    long = pd.concat(frames, ignore_index=True)
    yo = alt.YOffset("_ser:N", sort=[s[1] for s in series])
    color = alt.Color("_ser:N", title=None,
                      scale=alt.Scale(domain=[s[1] for s in series],
                                      range=[s[2] for s in series]))
    tip = [alt.Tooltip("%s:N" % name_col, title="المحصّل"),
           alt.Tooltip("_ser:N", title="البند"),
           alt.Tooltip("_lab:N", title="العدد")]
    for f_, lbl in tips:
        tip.append(alt.Tooltip("%s:Q" % f_, title=lbl))
    bars = alt.Chart(long).mark_bar().encode(
        y=y, yOffset=yo, x=x, color=color, tooltip=tip)
    nums = alt.Chart(long).mark_text(align="left", dx=4, fontSize=10,
                                     color=INK).encode(
        y=y, yOffset=yo, x=alt.X("_val:Q"), text=alt.Text("_lab:N"))
    names = alt.Chart(d).mark_text(align="left", fontSize=10, color=INK).encode(
        y=y, x=alt.value(2), text=alt.Text("_nm:N"))
    return _finish(alt.layer(bars, nums, names), title, height)


def _chart(chart, height=None):
    try:
        st.altair_chart(chart, **WIDE)
    except TypeError:  # pragma: no cover
        st.altair_chart(chart, use_container_width=True)


# ---------- التحقق من صحة الملفات المرفوعة (data validation) ----------
# الأعمدة المطلوبة مشتقّة من الكود نفسه:
#   شيت النشاط: enrich_activity / missing_map_view / collector_performance /
#                period_table_data بيقروا Created on و Debtor و Debitor Name و
#                Created by. عمود Team اختياري (بيستخدمه فلتر الفرق بس).
#   شيت الأرقام: build_phone_map بيدور على أوراق فيها Phone و Debitor.
#   ملف المكالمات: clean_calls بيقرأ Call Time و Direction و Status و From و To
#                و Call Activity Details و Talking و Ringing.
ACT_COLS = [
    ("Team", False, "STC II Mawada"),
    ("Created by", True, "STC II Mawada II روان عبدالعزيز"),
    ("Notes", False, "متابعة"),
    ("Created on", True, "2026-11-30 09:14:00"),
    ("Portfolio Type", False, "STC"),
    ("Debitor Name", True, "شركة المثال للتجارة"),
    ("Debtor", True, "1023456"),
    ("Account Number", False, "1023456"),
    ("Claim", False, "1250.00"),
    ("Amount", False, "1250.00"),
    ("Main State", False, "قيد المتابعة"),
    ("Sub State", False, "وعد بالسداد"),
]
PHONES_COLS = [
    ("Phone", True, "0551234567"),
    ("Debitor", True, "1023456"),
]
CALLS_COLS = [
    ("Call Time", True, "2026-11-30 09:14:22"),
    ("Direction", True, "Outbound"),
    ("Status", True, "Answered"),
    ("From", True, "0551112233"),
    ("To", True, "0551234567"),
    ("Call Activity Details", True, "Dialed: (0551234567)"),
    ("Talking", True, "0:02:15"),
    ("Ringing", True, "0:00:12"),
]

ACT_HINTS = [
    "عمود Team اختياري: لو مش موجود، فلتر الفرق بيختفي والأرقام بتتحسب لكل "
    "المحصّلين من غير أي رسالة خطأ.",
    "أي عمود زيادة بيتحفظ زي ما هو في ملف الإكسل الناتج، مش بيأثر على الحسابات.",
    "Created on لازم يكون تاريخ ووقت (مثال 2026-11-30 09:14:00)، و Debtor رقم "
    "العميل بنفس الشكل اللي في شيت الأرقام.",
]
PHONES_HINTS = [
    "المهم إن فيه ورقة واحدة على الأقل فيها العمودين Phone و Debitor مع بعض؛ "
    "اسم الورقة مش مهم، والتطبيق بيقرأ كل الأوراق اللي فيها العمودين دول.",
    "Phone بيتطبع لآخر 9 أرقام (05xxxxxxxx و +9665xxxxxxxx الاتنين شغالين).",
    "Debitor لازم يكون نفس رقم Debtor اللي في شيت النشاط، وإلا العميل هيطلع "
    "\"بدون أرقام في الشيت\".",
]
CALLS_HINTS = [
    "Direction لازم يكون واحد من: Outbound / Inbound / Inbound Queue.",
    "Talking و Ringing بصيغة h:mm:ss (مثال 0:02:15). Call Time لازم يكون تاريخ ووقت.",
    "بيشتغل CSV و XLSX. لو xlsx، بيقرأ الورقة اللي اسمها فيه call_reports، "
    "وإلا أول ورقة.",
]


def _near_name(cols, name):
    """عمود موجود بنفس الاسم بس بمسافات أو حروف مختلفة."""
    for c in cols:
        s = str(c)
        if s != name and s.strip().lower() == name.strip().lower():
            return s
    return None


def _date_bad(ser):
    """عدد الصفوف اللي فيها قيمة مش فاضية ومش تاريخ (بتوقف التطبيق)."""
    s = ser.astype(str).str.strip()
    mask = ~s.isin(["", "nan", "None", "NaT", "nat"])
    if not mask.any():
        return 0, ""
    try:
        parsed = pd.to_datetime(s.where(mask), errors="coerce", format="mixed")
    except Exception:  # pragma: no cover - نسخ pandas القديمة
        parsed = pd.Series([pd.NaT] * len(s), index=s.index)
    bad = mask & parsed.isna()
    ex = str(s[bad].iloc[0]) if bad.any() else ""
    return int(bad.sum()), ex


@st.cache_data(show_spinner=False)
def check_activity(b, fname):
    out = {"key": "act", "file": fname, "spec": ACT_COLS, "hints": ACT_HINTS,
           "rows": 0, "missing": [], "warn": [], "err": "", "ok": False,
           "label": ""}
    try:
        df = pd.read_excel(io.BytesIO(b), dtype=str)
    except Exception as e:
        out["err"] = ("مش قادر أقرأ الملف كـ Excel — اتأكدي إنه ملف xlsx حقيقي "
                      "(مش CSV أو ملف تاني بامتداد xlsx).")
        out["tech"] = html.escape(str(e))
        return out
    cols = [str(c) for c in df.columns]
    out["missing"] = [c for c, req, _ in ACT_COLS if req and c not in cols]
    for c, req, _ in ACT_COLS:
        if req and c not in cols:
            near = _near_name(cols, c)
            if near:
                out["warn"].append(
                    'فيه عمود اسمه "%s" قريب من "%s" بس مش مطابق — لازم يتسمى '
                    'بالظبط "%s" (من غير مسافات زيادة).'
                    % (html.escape(near), html.escape(c), html.escape(c)))
    out["rows"] = int(len(df))
    out["ok"] = (not out["missing"]) and (not out["err"]) and out["rows"] > 0
    out["label"] = "الملف سليم · %s صف" % _num(out["rows"])
    return out


@st.cache_data(show_spinner=False)
def check_phones(b, fname):
    out = {"key": "phones", "file": fname, "spec": PHONES_COLS,
           "hints": PHONES_HINTS, "rows": 0, "missing": [], "warn": [],
           "err": "", "ok": False, "label": ""}
    try:
        sheets = pd.read_excel(io.BytesIO(b), sheet_name=None, dtype=str)
    except Exception as e:
        out["err"] = ("مش قادر أقرأ الملف كـ Excel — اتأكدي إنه ملف xlsx حقيقي "
                      "(مش CSV أو ملف تاني بامتداد xlsx).")
        out["tech"] = html.escape(str(e))
        return out
    used, rows = [], 0
    for nm, df in sheets.items():
        cols = [str(c).strip() for c in df.columns]
        if "Phone" in cols and "Debitor" in cols:
            used.append(str(nm))
            s = df.iloc[:, cols.index("Phone")].astype(str).str.strip()
            rows += int((~s.isin(["", "nan", "None"])).sum())
    out["rows"] = rows
    if not used:
        out["missing"] = ["Phone", "Debitor"]
        out["warn"].append(
            "مفيش أي ورقة فيها العمودين Phone و Debitor مع بعض. الأوراق الموجودة "
            "في الملف: %s." % "، ".join(html.escape(str(x)) for x in sheets))
    else:
        out["warn"].append("بيقرأ من الورقة: %s"
                           % "، ".join(html.escape(u) for u in used))
    out["ok"] = (not out["missing"]) and rows > 0
    out["label"] = "الملف سليم · %s رقم (%s)" % (
        _num(rows), "، ".join(used))
    return out


@st.cache_data(show_spinner=False)
def check_calls(b, fname):
    out = {"key": "calls", "file": fname, "spec": CALLS_COLS,
           "hints": CALLS_HINTS, "rows": 0, "missing": [], "warn": [],
           "err": "", "ok": False, "label": ""}
    try:
        df = read_calls(io.BytesIO(b), fname or "")
    except Exception as e:
        out["err"] = ("مش قادر أقرأ الملف — لو CSV احفظيه بترميز UTF-8، أو "
                      "ارفعيه xlsx.")
        out["tech"] = html.escape(str(e))
        return out
    cols = [str(c) for c in df.columns]
    out["missing"] = [c for c, req, _ in CALLS_COLS if req and c not in cols]
    for c, req, _ in CALLS_COLS:
        if req and c not in cols:
            near = _near_name(cols, c)
            if near:
                out["warn"].append(
                    'فيه عمود اسمه "%s" قريب من "%s" بس مش مطابق — لازم يتسمى '
                    'بالظبط "%s".'
                    % (html.escape(near), html.escape(c), html.escape(c)))
    out["rows"] = int(len(df))
    if not out["missing"]:
        for c in ("Talking", "Ringing"):
            if c in cols:
                s = df[c].astype(str).str.strip()
                s = s[~s.isin(["", "nan", "None"])]
                bad = 0
                for v in s.tolist():
                    try:
                        talk_secs(v)
                        if len(str(v).split(":")) != 3:
                            bad += 1
                    except Exception:
                        bad += 1
                if bad:
                    out["warn"].append(
                        "عمود %s فيه %s صف مش بصيغة h:mm:ss — الصفوف دي بتتحسب "
                        "صفر مدة." % (c, _num(bad)))
    out["ok"] = (not out["missing"]) and (not out["err"]) and out["rows"] > 0
    out["label"] = "الملف سليم · %s مكالمة" % _num(out["rows"])
    return out


def _tick(chk):
    """علامة صح خضراء جنب كل ملف بعد ما يعدّي."""
    if not chk:
        return
    if chk["ok"]:
        st.markdown('<div class="ok">✓ %s</div>' % html.escape(chk["label"]),
                    unsafe_allow_html=True)
    else:
        st.markdown('<div class="bad">✗ الملف فيه مشكلة — التفاصيل تحت</div>',
                    unsafe_allow_html=True)


def _guide_html(spec, hints):
    """جدول الأعمدة المتوقعة بالترتيب + مثال صف واحد."""
    cells = "".join(
        '<div class="vcell"><span class="vcol">%s%s</span>'
        '<span class="vex">%s</span></div>'
        % ("★ " if req else "", html.escape(c), html.escape(str(v)))
        for c, req, v in spec)
    tip = "".join('<div class="vhint">• %s</div>' % h for h in hints)
    return ('<div class="vsub">المفروض ترفعه إزاي</div>'
            '<div class="vgrid">%s</div>'
            '<div class="vhint">★ = عمود إلزامي، والترتيب من اليمين للشمال. '
            'القيم اللي تحت اسم كل عمود مثال للشكل بس.</div>%s' % (cells, tip))


def validation_html(chk):
    """صندوق خطأ واضح: اسم الملف + الناقص بالظبط + إرشاد الرفع."""
    name = html.escape(str(chk["file"]))
    if chk["err"] and not chk["missing"]:
        head = "%s: فيه قيم مش مفهومة" % name
    elif chk["missing"]:
        head = "%s: ناقص أعمدة مطلوبة" % name
    else:
        head = "%s: مفيش صفوف بيانات" % name
    lines = []
    if chk["missing"]:
        lines.append('<div class="vline">الأعمدة الناقصة: <b>%s</b></div>'
                     % "، ".join(html.escape(m) for m in chk["missing"]))
    if chk["err"]:
        lines.append('<div class="vline">%s</div>' % chk["err"])
    if not chk["missing"] and not chk["err"]:
        lines.append('<div class="vline">الملف مفتوح لكن مفيهوش أي صف بيانات، '
                     'فمفيش حاجة تتحسب.</div>')
    for w in chk["warn"]:
        lines.append('<div class="vline">%s</div>' % w)
    tech = ('<div class="vtech">%s</div>' % chk["tech"]) if chk.get("tech") else ""
    return ('<div class="vbox"><div class="vtitle">✗ %s</div>%s%s%s</div>'
            % (head, "".join(lines),
               _guide_html(chk["spec"], chk["hints"]), tech))


# ---------- بناء كل البيانات (مُخزّنة مؤقتاً على محتوى الملفات) ----------
def _act_bytes(act_b, team):
    """يرجع (الشيت بعد فلترة الفريق, بايتاته)."""
    act_all = pd.read_excel(io.BytesIO(act_b), dtype=str)
    if not team or team == ALL_TEAMS:
        return act_all, act_b
    act = filter_team(act_all, team)
    buf = io.BytesIO()
    act.to_excel(buf, index=False)
    return act, buf.getvalue()


@st.cache_data(show_spinner=False)
def compute_all(act_b, phones_b, calls_b, calls_name, team=None, ver=APP_VER):
    n2c = build_phone_map(io.BytesIO(phones_b))
    cleaned = clean_calls(read_calls(io.BytesIO(calls_b), calls_name), n2c)
    act, act_b_f = _act_bytes(act_b, team)
    enriched, cleaned_p, missing, summary = process(
        io.BytesIO(act_b_f), io.BytesIO(phones_b), io.BytesIO(calls_b), calls_name)
    daily, total, info = collector_performance(cleaned, act, n2c)
    pdata = period_table_data(cleaned, act, n2c)
    summ = build_collector_summary(enriched)
    metrics = metrics_table(daily, total, pdata, summ)
    return {"enriched": enriched, "cleaned": cleaned, "missing": missing,
            "summary": summary, "daily": daily, "total": total, "info": info,
            "pdata": pdata, "summ": summ, "metrics": metrics, "act": act,
            "n2c": n2c}


@st.cache_data(show_spinner=False)
def wb_activity(act_b, phones_b, calls_b, calls_name, team=None):
    act, act_b_f = _act_bytes(act_b, team)
    enriched, cleaned, missing, _ = process(
        io.BytesIO(act_b_f), io.BytesIO(phones_b), io.BytesIO(calls_b), calls_name)
    return build_output_workbook(enriched, cleaned, missing)


@st.cache_data(show_spinner=False)
def wb_collectors(act_b, phones_b, calls_b, calls_name, team=None):
    n2c = build_phone_map(io.BytesIO(phones_b))
    cleaned = clean_calls(read_calls(io.BytesIO(calls_b), calls_name), n2c)
    act, _ = _act_bytes(act_b, team)
    daily, total, info = collector_performance(cleaned, act, n2c)
    return build_collectors_workbook(daily, total, info)


@st.cache_data(show_spinner=False)
def wb_periods(act_b, phones_b, calls_b, calls_name, days_key, team=None):
    n2c = build_phone_map(io.BytesIO(phones_b))
    cleaned = clean_calls(read_calls(io.BytesIO(calls_b), calls_name), n2c)
    act, act_b_f = _act_bytes(act_b, team)
    enriched, _, _, _ = process(io.BytesIO(act_b_f), io.BytesIO(phones_b),
                                io.BytesIO(calls_b), calls_name)
    days = set(pd.to_datetime(d).date() for d in days_key) if days_key else None
    return build_periods_workbook(cleaned, act, n2c, enriched, days)


# ---------- الصفحة ----------
def main():
    st.set_page_config(page_title="لوحة متابعة المحصّلين", page_icon="📊",
                       layout="wide")
    st.markdown(DASH_CSS, unsafe_allow_html=True)
    _team_prev = st.session_state.get("team_pick")
    st.markdown(header_html(None if (not _team_prev or _team_prev == ALL_TEAMS)
                            else _team_prev), unsafe_allow_html=True)

    u1, u2, u3 = st.columns(3, gap="medium")
    # كل ملف بيتفحص أول ما يترفع: علامة صح خضراء لو سليم، وإلا رسالة واضحة
    with u1:
        act_f = st.file_uploader("1) شيت النشاط (xlsx)", type=["xlsx"], key="f_act")
        chk_act = check_activity(act_f.getvalue(), act_f.name) if act_f else None
        _tick(chk_act)
    with u2:
        phones_f = st.file_uploader("2) شيت الأرقام: رقم ← عميل (xlsx)",
                                    type=["xlsx"], key="f_phones")
        chk_phones = (check_phones(phones_f.getvalue(), phones_f.name)
                      if phones_f else None)
        _tick(chk_phones)
    with u3:
        calls_f = st.file_uploader("3) ملف المكالمات (csv أو xlsx)",
                                   type=["csv", "xlsx"], key="f_calls")
        chk_calls = (check_calls(calls_f.getvalue(), calls_f.name)
                     if calls_f else None)
        _tick(chk_calls)

    if not (act_f and phones_f and calls_f):
        st.session_state.pop("team_pick", None)
        st.markdown('<div class="note">اللوحة بتشتغل أوتوماتيك بعد ما تختاري الملفات '
                    'التلاتة. كل الحسابات على جهازك، مفيش أي بيانات بتترفع لأي سيرفر.'
                    '</div>', unsafe_allow_html=True)
        return

    # ---------- بوابة التحقق: مفيش أي حساب قبل ما الملفات التلاتة تعدّي ----------
    # التحقق الحاجب على شيت الأرقام بس
    bad = [c for c in (chk_phones,) if c and not c["ok"]]
    if bad:
        st.session_state.pop("team_pick", None)
        st.markdown('<div class="note">مفيش أي رقم اتحسب: اللوحة مش بتتعرض ناقصة. '
                    'صلّحي الملفات اللي تحت وارفعيها تاني.</div>',
                    unsafe_allow_html=True)
        for c in bad:
            st.markdown(validation_html(c), unsafe_allow_html=True)
        return

    act_b, phones_b, calls_b = act_f.getvalue(), phones_f.getvalue(), calls_f.getvalue()
    calls_name = calls_f.name or ""

    # ---------- اختيار الـ Team Leader ----------
    act_all = pd.read_excel(io.BytesIO(act_b), dtype=str)
    teams, team_blank, team_src = team_options(act_all)
    team = ALL_TEAMS
    if teams:
        tc1, tc2, tc3 = st.columns([1.15, 1.4, 1.45], gap="medium")
        with tc1:
            team = st.selectbox("Team Leader (الفريق)", [ALL_TEAMS] + teams,
                                key="team_pick")
        with tc2:
            sec_pick = st.selectbox("القسم", [ALL_SECTIONS] + SECTIONS,
                                    key="sec_pick")
        with tc3:
            if team == ALL_TEAMS:
                st.markdown('<div class="note">%d فريق في الشيت — اختاري فريق '
                            'لعرض محصّلينه بس.</div>' % len(teams),
                            unsafe_allow_html=True)
            else:
                _n, _txt = team_info(act_all, team)
                st.markdown('<div class="note">الفريق المختار: %s — كل الأرقام '
                            'والرسوم تحت للفريق ده بس.</div>' % _txt,
                            unsafe_allow_html=True)
        if team_blank:
            st.markdown('<div class="note">%d صف في شيت النشاط من غير فريق '
                        '(عمود Team فاضي) — بيظهروا في "كل الفرق" بس.</div>'
                        % team_blank, unsafe_allow_html=True)
    else:
        sc1, _sc2 = st.columns([1.4, 2.6], gap="medium")
        with sc1:
            sec_pick = st.selectbox("القسم", [ALL_SECTIONS] + SECTIONS,
                                    key="sec_pick")
        st.markdown('<div class="note">شيت النشاط مفيهوش عمود Team أو مفيش فيه '
                    'قيم — اختيار الفريق مش متاح، والأرقام لكل المحصّلين.</div>',
                    unsafe_allow_html=True)

    def _show(name):
        return sec_pick == ALL_SECTIONS or sec_pick == name

    try:
        with st.spinner("جاري تحليل البيانات..."):
            res = compute_all(act_b, phones_b, calls_b, calls_name, team, ver=APP_VER)
    except Exception as _e:
        st.markdown('<div class="vbox"><div class="vtitle">✗ حصلت مشكلة في قراءة '
                    'الملفات</div><div class="vline">%s</div></div>'
                    % html.escape(str(_e)), unsafe_allow_html=True)
        return
    t = ensure_cols(res["metrics"])
    pdata = res["pdata"]

    st.markdown(kpi_html(t), unsafe_allow_html=True)

    if _show('تغطية العملاء وحالة الرد'):
        # ---------- الجزء الأول: العملاء المتصل بهم والردود ----------
        st.markdown('<div class="sec">تغطية العملاء وحالة الرد</div>',
                    unsafe_allow_html=True)
        n1, n2 = st.columns(2, gap="medium")
        with n1:
            _chart(ranked_bars(
                t, "افادات بدون أي محاولة اتصال لكل محصّل",
                value_col="افادات بدون محاولة اتصال",
                label_fn=lambda r: _num(r["افادات بدون محاولة اتصال"]),
                tips=[("افادات بدون محاولة اتصال", "افادات بدون محاولة"),
                      ("activity_rows", "عدد الافادات")]))
        with n2:
            _chart(ranked_bars(
                t, "عملاء بدون أي محاولة اتصال لكل محصّل",
                value_col="clients_no_attempt",
                label_fn=lambda r: _num(r["clients_no_attempt"]),
                tips=[("clients_no_attempt", "عملاء بدون محاولة"),
                      ("clients_in_activity", "عملاء في النشاط")]))
        r2c1, r2c2 = st.columns(2, gap="medium")
        # أول عمود في الصفحة RTL بيظهر على اليمين: العملاء المتصل بهم يمين، والمتراكم شمال
        with r2c1:
            _chart(ranked_bars(
                t, "العملاء المتصل بهم لكل محصّل", value_col="clients_contacted",
                label_fn=lambda r: _num(r["clients_contacted"]),
                tips=[("clients_contacted", "العملاء المتصل بهم"),
                      ("clients_in_activity", "عملاء في النشاط")], height=330))
        with r2c2:
            _chart(ranked_bars(
                t, "عملاء تم الرد / لم يتم الرد لكل محصّل",
                series=[("clients_answered", "عملاء تم الرد", BLUES[1]),
                        ("clients_not_answered", "عملاء لم يتم الرد", BLUES[3])],
                tips=[("clients_answered", "تم الرد"),
                      ("clients_not_answered", "لم يتم الرد"),
                      ("clients_contacted", "الإجمالي (المتصل بهم)")],
                seg_labels=True, height=330))
        r3c1, r3c2 = st.columns(2, gap="medium")
        with r3c1:
            _chart(ranked_bars(
                t, "عملاء تم الرد لكل محصّل", value_col="clients_answered",
                label_fn=lambda r: _num(r["clients_answered"]),
                tips=[("clients_ratio", "تم الرد من المتصل بهم"),
                      ("clients_contacted", "العملاء المتصل بهم")]))
        with r3c2:
            _chart(ranked_bars(
                t, "عملاء لم يتم الرد لكل محصّل", value_col="clients_not_answered",
                label_fn=lambda r: _num(r["clients_not_answered"]),
                tips=[("clients_not_answered", "عملاء لم يتم الرد"),
                      ("clients_contacted", "العملاء المتصل بهم")]))
    if _show('إهدار الوقت وعدد المحاولات'):
        # ---------- الصف الأول: الوقت المهدر / المحاولات ----------
        st.markdown('<div class="sec">إهدار الوقت وعدد المحاولات</div>',
                    unsafe_allow_html=True)
        r1c1, r1c2 = st.columns(2, gap="medium")
        with r1c1:
            _chart(ranked_bars(
                t, "معدل إهدار الوقت لكل محصّل (الأعلى أولاً)",
                value_col="waste_rate",
                label_fn=lambda r: "%s · %s" % (r["waste_str"], r["wasted_hms"]),
                tips=[("waste_str", "معدل الإهدار"),
                      ("wasted_hms", "الوقت المهدر"),
                      ("work_hms", "ساعات العمل")]))
            st.markdown('<div class="note">معدل الإهدار = الوقت المهدر ÷ وقت ساعات العمل '
                        '(من أول افادة لآخر افادة في اليوم).</div>',
                        unsafe_allow_html=True)
        with r1c2:
            _chart(ranked_bars(
                t, "محاولات الاتصال لكل محصّل (تم الرد / لم يتم الرد)",
                series=[("answered", "تم الرد", BLUES[1]),
                        ("unanswered", "لم يتم الرد", BLUES[3])],
                label_fn=lambda r: "{:,.0f}".format(r["attempts"]),
                tips=[("answered", "تم الرد"),
                      ("unanswered", "لم يتم الرد"),
                      ("attempts", "إجمالي المحاولات"),
                      ("answer_str", "نسبة الرد")],
                seg_labels=True))
        r1c3, r1c4 = st.columns(2, gap="medium")
        with r1c3:
            _chart(ranked_bars(
                t, "المكالمات الصادرة والواردة لكل محصّل",
                series=[("out_n", "مكالمات صادرة", BLUES[2]),
                        ("in_n", "مكالمات واردة", BLUES[4])],
                label_fn=lambda r: _num(r["io_total"]),
                tips=[("out_n", "صادرة"), ("in_n", "واردة"),
                      ("io_total", "الإجمالي")],
                seg_labels=True))
            st.markdown('<div class="note">الصادرة بدون مكالمات السكربت، والواردة '
                        'المكالمات اللي العميل اتصل بيها فعلاً.</div>',
                        unsafe_allow_html=True)
        with r1c4:
            _chart(ranked_bars(
                t, "متوسط عدد محاولات الاتصال لكل عميل",
                value_col="apc", label_fn=lambda r: r["apc_str"],
                tips=[("apc_str", "المتوسط"), ("attempts", "عدد المحاولات"),
                      ("clients_contacted", "العملاء المتصل بهم")]))
            st.markdown('<div class="note">= إجمالي المحاولات ÷ العملاء المتصل بهم.</div>',
                        unsafe_allow_html=True)
    if _show('وقت الرنين ووقت المكالمات'):
        # ---------- الصف الثالث: الرنين ووقت المكالمة ----------
        st.markdown('<div class="sec">وقت الرنين ووقت المكالمات</div>',
                    unsafe_allow_html=True)
        r4c1, r4c2 = st.columns(2, gap="medium")
        with r4c1:
            _chart(ranked_bars(
                t, "متوسط وقت الرنين لكل مكالمة صادرة (المُجابة وغير المُجابة)",
                value_col="avg_ring", label_fn=lambda r: r["avg_ring_str"],
                tips=[("avg_ring_str", "متوسط الرنين"),
                      ("out_ring_hms", "إجمالي رنين الصادر"),
                      ("out_n", "مكالمات صادرة")]))
            st.markdown('<div class="note">متوسط الرنين = مجموع وقت الرنين لكل المكالمات '
                        'الصادرة (اللي رد عليها واللي ما رد) ÷ عدد المكالمات الصادرة. '
                        'مكالمات السكربت والوارد مش محسوبة.</div>',
                        unsafe_allow_html=True)
        with r4c2:
            _chart(ranked_bars(
                t, "وقت المكالمات لكل محصّل", value_col="talk",
                label_fn=lambda r: r["talk_hms"],
                tips=[("talk_hms", "وقت المكالمة"), ("ring_hms", "وقت الرنين"),
                      ("total_hms", "الوقت الكلي")]))
        r4c3, r4c4 = st.columns(2, gap="medium")
        with r4c3:
            _chart(ranked_bars(
                t, "متوسط وقت المكالمة لكل عميل",
                value_col="adc", label_fn=lambda r: r["adc_str"],
                tips=[("adc_str", "المتوسط"), ("talk_hms", "وقت المكالمات"),
                      ("clients_contacted", "العملاء المتصل بهم")]))
            st.markdown('<div class="note">= إجمالي وقت المكالمات ÷ العملاء المتصل بهم.</div>',
                        unsafe_allow_html=True)
        with r4c4:
            _chart(ranked_bars(
                t, "مجموع وقت المكالمات + وقت الرنين لكل محصّل",
                value_col="total", label_fn=lambda r: r["total_hms"],
                tips=[("total_hms", "المجموع"), ("talk_hms", "وقت المكالمات"),
                      ("ring_hms", "وقت الرنين")]))
            st.markdown('<div class="note">= وقت المكالمات + وقت الرنين لكل المحاولات '
                        '(المُجابة وغير المُجابة، صادر ووارد).</div>',
                        unsafe_allow_html=True)
    if _show('التغطية اليومية وسرعة الاتصال'):
        # ---------- الصف الرابع: مؤشرات إضافية ----------
        st.markdown('<div class="sec">التغطية اليومية وسرعة الاتصال</div>',
                    unsafe_allow_html=True)
        r5c1, r5c2 = st.columns(2, gap="medium")
        with r5c1:
            _chart(ranked_bars(
                t, "متوسط نسبة التغطية اليومية (المغطى ÷ 150)",
                value_col="coverage_pct", label_fn=lambda r: r["coverage_str"],
                target=1.0, target_label="الهدف: 150 عميل = 100%",
                tips=[("coverage_str", "نسبة التغطية"),
                      ("covered_str", "مجموع عملاء التواصل الفعلي (مميزين في كل يوم)"),
                      ("cov_avg_str", "متوسط عملاء التواصل الفعلي في اليوم"),
                      ("cov_days", "أيام العمل")]))
            st.markdown('<div class="note">التغطية = عدد عملاء التواصل الفعلي (بدون تكرار) '
                        'اللي المحصّل اتصل بيهم في اليوم ÷ 150، ثم المتوسط على أيام العمل. '
                        'الخط الأحمر هو الهدف (150 عميل = 100%).</div>', unsafe_allow_html=True)
        with r5c2:
            _chart(ranked_bars(
                t, "متوسط محاولات الاتصال في ساعة العمل",
                value_col="calls_per_hour", label_fn=lambda r: r["cph_str"],
                tips=[("cph_str", "محاولة/ساعة"), ("attempts", "عدد المحاولات"),
                      ("work_hms", "ساعات العمل")]))
            st.markdown('<div class="note">ساعات العمل = من أول افادة لآخر افادة في اليوم.</div>',
                        unsafe_allow_html=True)
    if _show('المحاولات يوم بيوم'):
        # ---------- يوم بيوم ----------
        st.markdown('<div class="sec">المحاولات يوم بيوم</div>',
                    unsafe_allow_html=True)
        dl = daily_frame(res["enriched"], res["cleaned"])
        _chart(ranked_bars(
            dl, "تم الرد / لم يتم الرد لكل يوم", series=[
                ("answered", "تم الرد", BLUES[1]),
                ("unanswered", "لم يتم الرد", BLUES[3])],
            label_fn=lambda r: r["attempts_str"],
            tips=[("attempts_str", "إجمالي المحاولات"),
                  ("clients_no_attempt", "عملاء بدون محاولة")],
            sort_field="name", sort_order="ascending",
            height=int(min(280, 110 + 40 * max(len(dl), 1))),
            seg_labels=True, bar_size=34))
    if _show('ملخص الفترة بالأرقام'):
        # ---------- ملخص الفترة ----------
        st.markdown('<div class="sec">ملخص الفترة بالأرقام</div>',
                    unsafe_allow_html=True)
        tt = res["total"].copy()
        tt["collector"] = tt["collector"].map(short_name)
        _tbl = tt[TOTAL_COLS].rename(columns=AR_SCREEN)
        _cfg = {}
        for _c in _tbl.columns:
            try:
                _cfg[_c] = st.column_config.Column(_c, alignment="center")
            except TypeError:  # نسخة ستريملت قديمة بدون alignment
                _cfg = {}
                break
        st.dataframe(_tbl, hide_index=True, column_config=_cfg or None, **WIDE)
    # ---------- الملفات ----------
    with st.expander("تحميل ملفات الإكسل"):
        st.download_button(
            "تحميل الشيت المحدّث",
            wb_activity(act_b, phones_b, calls_b, calls_name, team),
            "activity_updated_daymatch.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_act")

        st.download_button(
            "تحميل ملخص المحصّلين (Excel)",
            wb_collectors(act_b, phones_b, calls_b, calls_name, team),
            "collectors_performance.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_coll")

        if len(res["missing"]):
            st.markdown("**عملاء في النشاط بدون أرقام في شيت الأرقام**")
            st.dataframe(res["missing"], hide_index=True, **WIDE)


if __name__ == "__main__":
    main()
