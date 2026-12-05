# -*- coding: utf-8 -*-
"""
ربط النشاط بالمكالمات - نسخة المطابقة اليومية (v2 rules)

قواعد المطابقة:
- المطابقة برقم الهاتف المُطبّع (9 أرقام) -> العميل، من كلتا ورقتي ملف الأرقام
  (بما فيها الأرقام المسندة لأكثر من عميل)، وبنفس اليوم فقط (تاريخ Created on
  = تاريخ Call Time). لا يوجد أي تراكم بين الأيام.
- مكالمات Call Script (711) الصادرة تُحسب محاولة فقط، ولا تُحسب أبداً
  مكالمة مردوداً عليها ولا مكالمة فعلية. وفي أداء المحصّلين تُنسب للمحصّل
  صاحب العميل (نفس اليوم) وتُحسب محاولة.
- المكالمة الفعلية = صادر تم الرد عليه، أو وارد تم الرد عليه بمدة تحدث > 0.
- عدد المكالمات الواردة يُحسب بالأرجل (legs) شاملاً أرجل الطابور
  (Inbound Queue): المكالمة الواحدة قد تظهر كأكثر من رجل.
- يقبل ملف المكالمات CSV أو XLSX.
- كل المعالجة تتم محلياً على الجهاز، لا يُرفع أي شيء لأي خادم.
"""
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
            first, last = g["_ts"].min(), g["_ts"].max()
            work_h = (last - first).total_seconds() / 3600.0
            key = (coll, day)
            d = dd.loc[key] if key in dd.index else None

            def v(col):
                return int(d[col]) if d is not None and pd.notna(d[col]) else 0
            wasted = _wasted_minutes(g["_ts"].tolist())
            rows.append({
                "collector": coll, "p1": p1, "p2": p2,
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


def render_collectors_page(st, cleaned, act, num2clients):
    daily, total, info = collector_performance(cleaned, act, num2clients)
    st.subheader("إجمالي أداء المحصّلين")
    c = st.columns(4)
    c[0].metric("عدد المحصّلين", len(total))
    c[1].metric("إجمالي المحاولات (صادر ووارد)", int(total["attempts"].sum()))
    c[2].metric("إجمالي العملاء المتصل بهم (صادر ووارد)", int(total["clients_contacted"].sum()))
    c[3].metric("إجمالي العملاء بدون محاولة", int(total["clients_no_attempt"].sum()))
    st.caption("الاتصال بالعميل يُحسب سواء بدأه المحصّل أو العميل. العملاء أعداد مميزة، والمحاولات والوقت يشملان الصادر والواردة، وتُنسب للمحصّل صاحب الافادة.")
    t = total.copy(); t["collector"] = t["collector"].map(short_name)
    import altair as alt
    st.markdown("#### المحاولات (صادر ووارد) والرد عليها لكل محصّل")
    st.markdown('<div style="direction:rtl;text-align:right;font-size:15px;margin:0 0 8px;color:#49335B"><span style="color:#1976D2">● محاولات</span> &nbsp; <span style="color:#64B5F6">● تم الرد</span> &nbsp; <span style="color:#E53935">● لم يرد</span></div>', unsafe_allow_html=True)
    calls_chart = t[["collector", "attempts", "answered", "unanswered"]].melt(
        id_vars="collector", var_name="metric", value_name="count")
    calls_chart["metric"] = calls_chart["metric"].map({
        "attempts": "محاولات", "answered": "تم الرد", "unanswered": "لم يرد"})
    calls_plot = alt.Chart(calls_chart).mark_bar().encode(
        x=alt.X("collector:N", sort=None, title="المحصّل", axis=alt.Axis(labelAngle=-35, labelLimit=120, labelFontSize=11)),
        xOffset=alt.XOffset("metric:N"), y=alt.Y("count:Q", title="عدد المكالمات"),
        color=alt.Color("metric:N", title="نوع المكالمة", legend=None),
        tooltip=["collector:N", "metric:N", "count:Q"]
    ).properties(height=390).configure_view(strokeOpacity=0).configure_axis(labelFont="Cairo", titleFont="Cairo")
    st.altair_chart(calls_plot, use_container_width=True)
    st.markdown("#### العملاء لكل محصّل، الصادر والوارد")
    st.markdown('<div style="direction:rtl;text-align:right;font-size:15px;margin:0 0 8px;color:#49335B"><span style="color:#1976D2">● تم التواصل</span> &nbsp; <span style="color:#E53935">● تم الرد</span> &nbsp; <span style="color:#FB8C00">● لم يتم الرد</span> &nbsp; <span style="color:#757575">● بدون محاولة</span></div>', unsafe_allow_html=True)
    clients_chart = t[["collector", "clients_contacted", "clients_answered",
                       "clients_not_answered", "clients_no_attempt"]].melt(
        id_vars="collector", var_name="metric", value_name="count")
    clients_chart["metric"] = clients_chart["metric"].map({
        "clients_contacted": "تم التواصل", "clients_answered": "تم الرد",
        "clients_not_answered": "لم يتم الرد", "clients_no_attempt": "بدون محاولة"})
    clients_plot = alt.Chart(clients_chart).mark_bar().encode(
        x=alt.X("collector:N", sort=None, title="المحصّل", axis=alt.Axis(labelAngle=-35, labelLimit=120, labelFontSize=11)),
        xOffset=alt.XOffset("metric:N"), y=alt.Y("count:Q", title="عدد العملاء"),
        color=alt.Color("metric:N", title="حالة العملاء", legend=None),
        tooltip=["collector:N", "metric:N", "count:Q"]
    ).properties(height=420).configure_view(strokeOpacity=0).configure_axis(labelFont="Cairo", titleFont="Cairo")
    st.altair_chart(clients_plot, use_container_width=True)
    st.markdown("#### ملخص الفترة (الأرقام لكل محصّل)")
    st.dataframe(t[TOTAL_COLS].rename(columns=AR), use_container_width=True,
                 hide_index=True)
    st.markdown("#### يوم بيوم")
    names = ["الكل"] + [short_name(x) for x in total["collector"]]
    pick = st.selectbox("المحصّل", names)
    d = daily.copy(); d["short"] = d["collector"].map(short_name)
    if pick != "الكل":
        d = d[d["short"] == pick]
    d["date"] = d["date"].astype(str)
    d = d.assign(collector=d["short"])
    st.dataframe(d[DAILY_COLS].rename(columns=AR), use_container_width=True,
                 hide_index=True)
    with st.expander("ملاحظات التغطية"):
        st.write(f"- بدون عميل مطابق في ملف الأرقام: {info['out_no_client']:,}")
        st.write(f"- العميل بلا صف نشاط في نفس اليوم: {info['out_client_no_activity_that_day']:,}")
        st.write(f"- عميل-يوم له أكثر من محصّل: {info['client_days_multi_collector']} "
                 f"(يُحسب العميل لكل محصّل كتب عنده افادة)")
    st.download_button("تحميل ملخص المحصّلين (Excel)",
                       build_collectors_workbook(daily, total, info),
                       "collectors_performance.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


THEME_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700&display=swap');
:root { --p:#4F008C; --p2:#7B2FBE; --soft:#F3EAFB; --accent:#FF375E; --ink:#27163A; }
html, body, [class*="css"], .stApp { font-family:'Cairo','Segoe UI',sans-serif; direction:rtl; }
.stApp { background:#FAF7FD; color:var(--ink); text-align:right; }
header[data-testid="stHeader"] { background:transparent; }
.hdr { background:linear-gradient(135deg,#4F008C 0%,#7B2FBE 100%); color:#fff;
  text-align:right; padding:20px 28px; border-radius:16px; margin:6px 0 22px;
  border-bottom:4px solid var(--accent); box-shadow:0 6px 18px rgba(79,0,140,.18); }
.hdr-t { font-size:1.8rem; font-weight:700; line-height:1.5; }
.hdr-s { font-size:1rem; opacity:.9; margin-top:2px; }
.logo-placeholder { min-height:92px; border:1px dashed #B99AD5; border-radius:14px;
  background:#fff; color:#806299; display:flex; align-items:center; justify-content:center;
  font-weight:600; text-align:center; padding:8px; }
h1, h2, h3, h4, p, label, [data-testid="stMetricLabel"] { text-align:right; }
h2, h3, h4 { color:var(--p) !important; font-weight:700 !important; }
section[data-testid="stSidebar"] { background:var(--soft); border-left:1px solid #E1CDF3; }
section[data-testid="stSidebar"] * { text-align:right; }
.stButton > button, .stDownloadButton > button { background:var(--p); color:#fff; border:0;
  border-radius:10px; padding:.55rem 1.6rem; font-weight:600; }
.stButton > button:hover, .stDownloadButton > button:hover { background:var(--p2); color:#fff; }
[data-testid="stFileUploader"] section { background:#fff; border:1.5px dashed var(--p2); border-radius:12px; }
[data-testid="stFileUploader"] label p { color:var(--p); font-weight:600; }
[data-testid="stDataFrame"] { border:1px solid #E1CDF3; border-radius:10px; }
[data-testid="stMetric"] { background:#fff; border:1px solid #E8DDF1; border-radius:12px;
  padding:14px 16px; box-shadow:0 3px 10px rgba(79,0,140,.06); }
div[role="radiogroup"] label[data-baseweb="radio"] div:first-child { border-color:var(--p) !important; }
</style>
"""


def apply_theme(st):
    st.markdown(THEME_CSS, unsafe_allow_html=True)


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
def main():
    import streamlit as st
    st.set_page_config(page_title="نظام متابعة مكالمات المحصلين", page_icon="📞", layout="wide")
    apply_theme(st)
    logo_path = None
    for _n in ("ejada_logo.png", "ejada_logo.jpg", "ejada_logo.jpeg"):
        if Path(__file__).with_name(_n).exists():
            logo_path = Path(__file__).with_name(_n)
            break
    logo_col, title_col = st.columns([1, 5])
    with logo_col:
        if logo_path is not None:
            st.image(str(logo_path), use_container_width=True)
        else:
            st.markdown('<div class="logo-placeholder">شعار الشركة</div>', unsafe_allow_html=True)
    with title_col:
        st.markdown(
            '<div class="hdr"><div class="hdr-t">نظام متابعة مكالمات المحصلين</div>'
            '<div class="hdr-s">متابعة النشاط والمكالمات اليومية</div></div>',
            unsafe_allow_html=True)

    page = st.sidebar.radio("الصفحة", ["ربط النشاط بالمكالمات", "أداء المحصّلين"])
    act_f = st.file_uploader("1) شيت النشاط (xlsx)", type=["xlsx"])
    phones_f = st.file_uploader("2) شيت الأرقام: رقم -> عميل (xlsx)", type=["xlsx"])
    calls_f = st.file_uploader("3) ملف المكالمات (csv أو xlsx)", type=["csv", "xlsx"])

    if page == "أداء المحصّلين":
        if act_f and phones_f and calls_f and st.button("تشغيل"):
            with st.spinner("جاري المعالجة..."):
                n2c = build_phone_map(phones_f)
                cleaned = clean_calls(read_calls(calls_f, calls_f.name), n2c)
                act = pd.read_excel(io.BytesIO(act_f.getvalue()), dtype=str)
                st.session_state["coll"] = (cleaned, act, n2c)
        if "coll" in st.session_state:
            render_collectors_page(st, *st.session_state["coll"])
        return

    if act_f and phones_f and calls_f and st.button("تشغيل"):
        with st.spinner("جاري المعالجة..."):
            act_bytes = act_f.getvalue()
            phones_bytes = phones_f.getvalue()
            enriched, cleaned, missing, summary = process(
                io.BytesIO(act_bytes), io.BytesIO(phones_bytes), calls_f, calls_f.name)
            data = build_output_workbook(enriched, cleaned, missing)
            n2c = build_phone_map(io.BytesIO(phones_bytes))
            act_raw = pd.read_excel(io.BytesIO(act_bytes), dtype=str)
            st.session_state["match"] = (enriched, cleaned, missing, data, n2c, act_raw)

    if "match" in st.session_state:
        enriched, cleaned, missing, data, n2c, act_raw = st.session_state["match"]
        st.subheader("ملخص محاولات الاتصال حسب اليوم")
        st.markdown('<div style="direction:rtl;text-align:right;font-size:15px;margin:0 0 8px;color:#49335B"><span style="color:#1976D2">● إجمالي المحاولات</span> &nbsp; <span style="color:#64B5F6">● تم الرد</span> &nbsp; <span style="color:#E53935">● لم يرد</span> &nbsp; <span style="color:#757575">● عملاء بالنشاط بدون محاولة</span></div>', unsafe_allow_html=True)
        chart = build_activity_daily_chart(enriched, cleaned)
        if len(chart):
            import altair as alt
            chart_long = chart.reset_index().melt(id_vars="اليوم", var_name="المؤشر", value_name="العدد")
            activity_plot = alt.Chart(chart_long).mark_bar().encode(
                x=alt.X("اليوم:N", title="اليوم"), xOffset=alt.XOffset("المؤشر:N"),
                y=alt.Y("العدد:Q", title="العدد"), color=alt.Color("المؤشر:N", title="المؤشر", legend=None),
                tooltip=["اليوم:N", "المؤشر:N", "العدد:Q"]
            ).properties(height=340).configure_view(strokeOpacity=0).configure_axis(
                labelFont="Cairo", titleFont="Cairo")
            st.altair_chart(activity_plot, use_container_width=True)
            st.caption("عدد المحاولات يشمل أرجل المكالمات الصادرة والواردة؛ والرد يُحسب عند وجود إجابة ومكالمة فعلية.")
        else:
            st.info("لا توجد مكالمات أو بيانات نشاط لعرضها.")

        st.subheader("عملاء في النشاط بدون أرقام في شيت الأرقام")
        if len(missing):
            st.dataframe(missing, use_container_width=True, hide_index=True)
        else:
            st.write("لا يوجد — كل العملاء لهم أرقام.")

        st.download_button(
            "تحميل الشيت المحدّث", data, "activity_updated_daymatch.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.subheader("جدول الفترات (مجمع اليوم / الفترة الأولى / الفترة الثانية)")
        day_list = sorted(pd.to_datetime(act_raw["Created on"], errors="coerce").dropna().dt.date.unique())
        pick_day = st.selectbox("اليوم", ["كل الأيام"] + [str(d) for d in day_list])
        sel = None if pick_day == "كل الأيام" else {d for d in day_list if str(d) == pick_day}
        with st.spinner("جاري بناء الجدول..."):
            periods_xlsx = build_periods_workbook(cleaned, act_raw, n2c, enriched, sel)
        st.download_button(
            "تحميل جدول الفترات (Excel)", periods_xlsx, "periods_table.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption("المكالمات الناجحة تُترك فارغة. الفترة الأولى قبل 1:00 م والثانية من 1:00 م.")


if __name__ == "__main__":
    main()
