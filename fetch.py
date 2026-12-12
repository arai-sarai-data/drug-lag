"""ドラッグラグ年表：米国FDA（Drugs@FDA）、欧州EMA（EPAR一覧）、日本PMDA（新医薬品の承認品目一覧・英語版）の承認日を、
有効成分名（英語の一般名）でつなぎ、日本の承認が海外より何年遅れたかを並べる。"""
import datetime as dt
import io
import json
import re
import statistics
from collections import defaultdict

import pandas as pd

from lib import oc

FDA_ZIP = "https://download.open.fda.gov/drug/drugsfda/drug-drugsfda-0001-of-0001.json.zip"
EMA_PAGE = "https://www.ema.europa.eu/en/medicines/download-medicine-data"
PMDA_PAGE = "https://www.pmda.go.jp/english/review-services/reviews/approved-information/drugs/0002.html"
FROM = dt.date(2005, 1, 1)

SALTS = r"""hydrochloride|dihydrochloride|hydrobromide|sodium|disodium|potassium|calcium|magnesium|mesylate|mesilate|dimesylate|maleate|sulfate|sulphate|
tosylate|tosilate|besylate|besilate|fumarate|hemifumarate|succinate|tartrate|bitartrate|citrate|acetate|diacetate|phosphate|bromide|chloride|hydrate|
monohydrate|dihydrate|trihydrate|sesquihydrate|hemihydrate|anhydrous|ethanolate|meglumine|tromethamine|lysine|arginine|olamine|malate|lactate|
gluconate|oxalate|camsylate|esylate|edisylate|napsylate|benzoate|propionate|dipropionate|valerate|furoate|pivoxil|hyclate|monosodium|trisodium|
genetical recombination|recombinant|for injection|injection|tablets?|capsules?|\(.*?\)|\[.*?\]"""
SALTS = re.compile(r"\b(" + SALTS.replace("\n", "") + r")\b", re.I)


def norm_one(s):
    s = SALTS.sub(" ", s.lower())
    s = re.sub(r"[^a-z0-9\- ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" -")
    return s


def key_of(name):
    parts = re.split(r",|;|/|\band\b|\+", str(name), flags=re.I)
    ks = sorted({norm_one(p) for p in parts if norm_one(p) and len(norm_one(p)) >= 4})
    return " + ".join(ks)


def parse_date(s):
    s = str(s).strip()
    for f in ("%Y%m%d", "%Y-%m-%d", "%d/%m/%Y", "%b. %d, %Y", "%b %d, %Y", "%B %d, %Y", "%Y/%m/%d", "%d %B %Y", "%d %b %Y"):
        try:
            return dt.datetime.strptime(s.replace("Sept.", "Sep."), f).date()
        except ValueError:
            pass
    try:
        d = pd.to_datetime(s, errors="coerce")
        return None if pd.isna(d) else d.date()
    except Exception:
        return None


def fda():
    files = oc.unzip(oc.get(FDA_ZIP, cache="drugsfda.zip"))
    j = json.loads(next(iter(files.values())))
    first = {}
    for a in j["results"]:
        if not re.match(r"(NDA|BLA)", a.get("application_number", "")):
            continue
        d = None
        for s in a.get("submissions", []) or []:
            if s.get("submission_type") == "ORIG" and s.get("submission_status") == "AP":
                dd = parse_date(s.get("submission_status_date"))
                if dd and (d is None or dd < d):
                    d = dd
        if not d:
            continue
        for p in a.get("products", []) or []:
            k = key_of(", ".join(i.get("name", "") for i in p.get("active_ingredients", []) or []))
            if k and (k not in first or d < first[k][0]):
                first[k] = (d, p.get("brand_name", ""), a.get("sponsor_name", ""))
    oc.check(len(first) > 1500, "FDAの成分が少なすぎます(%d)" % len(first))
    return first


def ema():
    xl = [u for u in oc.links(EMA_PAGE, r"\.xlsx") if re.search(r"medicine", u, re.I) and not re.search(r"veterinary|post|referral|pip|orphan|shortage|dhpc|psusa", u, re.I)]
    oc.check(xl, "EMAの医薬品一覧（Excel）が見つかりません")
    df = None
    for u in xl:
        raw = pd.read_excel(io.BytesIO(oc.get(u, cache="ema_" + u.rsplit("/", 1)[-1])), header=None)
        hrow = next((i for i in range(min(30, len(raw))) if any("active substance" in str(x).lower() for x in raw.iloc[i])), None)
        if hrow is None:
            continue
        df = raw.iloc[hrow + 1:].copy()
        df.columns = [str(c).strip() for c in raw.iloc[hrow]]
        break
    oc.check(df is not None, "EMAの一覧の形式が想定と違います")
    c_cat = oc.col(df, "Category", required=False)
    c_inn = oc.col(df, "International non-proprietary name", required=False) or oc.col(df, "Active substance")
    c_name = oc.col(df, "Name of medicine", required=False) or oc.col(df, "Medicine name", required=False)
    c_date = (oc.col(df, "Marketing authorisation date", required=False) or oc.col(df, "authorisation date", required=False)
              or oc.col(df, "decision date"))
    c_gen = oc.col(df, "Generic", required=False)
    c_bio = oc.col(df, "Biosimilar", required=False)
    first = {}
    for _, r in df.iterrows():
        if c_cat and str(r[c_cat]).strip().lower() not in ("human", ""):
            continue
        if (c_gen and str(r[c_gen]).strip().lower() in ("yes", "true", "1")) or (c_bio and str(r[c_bio]).strip().lower() in ("yes", "true", "1")):
            continue
        d = parse_date(r[c_date])
        k = key_of(r[c_inn])
        if d and k and (k not in first or d < first[k][0]):
            first[k] = (d, str(r[c_name]) if c_name else "", "")
    oc.check(len(first) > 800, "EMAの成分が少なすぎます(%d)" % len(first))
    return first


def pmda():
    import pdfplumber
    pdfs = oc.links(PMDA_PAGE, r"\.pdf$")
    oc.check(pdfs, "PMDAの承認品目一覧（PDF）が見つかりません")
    first = {}
    rows = 0
    with pdfplumber.open(io.BytesIO(oc.get(pdfs[0], cache="pmda_" + pdfs[0].rsplit("/", 1)[-1]))) as pdf:
        hdr = None
        for pg in pdf.pages:
            for t in pg.extract_tables():
                for r in t:
                    c = [re.sub(r"\s+", " ", str(x or "")).strip() for x in r]
                    low = [x.lower() for x in c]
                    if any("active ingredient" in x for x in low) or any("approval" in x and "date" in x for x in low):
                        hdr = {"date": next((i for i, x in enumerate(low) if "date" in x), None),
                               "ing": next((i for i, x in enumerate(low) if "active ingredient" in x or "non-proprietary" in x or "generic name" in x), None),
                               "brand": next((i for i, x in enumerate(low) if "brand" in x or "product name" in x), None)}
                        continue
                    if not hdr or hdr["ing"] is None or hdr["ing"] >= len(c):
                        continue
                    d = parse_date(c[hdr["date"]]) if hdr["date"] is not None and hdr["date"] < len(c) else None
                    if not d:
                        m = re.search(r"([A-Z][a-z]{2}\.? \d{1,2}, \d{4})", " ".join(c))
                        d = parse_date(m.group(1)) if m else None
                    k = key_of(c[hdr["ing"]])
                    if d and k:
                        rows += 1
                        if k not in first or d < first[k][0]:
                            first[k] = (d, c[hdr["brand"]] if hdr["brand"] is not None and hdr["brand"] < len(c) else "", "")
    oc.log("pmda rows", rows, "ingredients", len(first))
    oc.check(len(first) > 500, "PMDAの成分が少なすぎます(%d)" % len(first))
    return first


def yrs(a, b):
    return (a - b).days / 365.25


def run():
    us, eu, jp = fda(), ema(), pmda()
    keys = set(us) | set(eu)
    today = dt.date.today()
    lag, missing, jpfirst = [], [], []
    for k in keys:
        u, e = us.get(k), eu.get(k)
        dates = [x[0] for x in (u, e) if x]
        f = min(dates)
        if f < FROM:
            continue
        brand = (u or e)[1]
        row = {"ing": k, "brand": brand.title() if brand.isupper() else brand, "us": u[0].isoformat() if u else None,
               "eu": e[0].isoformat() if e else None, "first": f.isoformat()}
        j = jp.get(k)
        if j:
            row["jp"] = j[0].isoformat()
            row["lag"] = yrs(j[0], f)
            (lag if row["lag"] > 0 else jpfirst).append(row)
        elif f < today - dt.timedelta(days=365):
            row["wait"] = yrs(today, f)
            missing.append(row)
    oc.check(len(lag) > 200 and len(missing) > 50, "照合できた薬が少なすぎます(ラグ%d, 未承認%d)" % (len(lag), len(missing)))
    lag.sort(key=lambda r: -r["lag"])
    missing.sort(key=lambda r: -r["wait"])
    jpfirst.sort(key=lambda r: r["lag"])
    byy = defaultdict(lambda: {"lags": [], "n": 0, "jp": 0})
    for r in lag + jpfirst + missing:
        y = r["first"][:4]
        b = byy[y]; b["n"] += 1
        if "lag" in r:
            b["jp"] += 1; b["lags"].append(r["lag"])
    years = [{"year": y + "年", "median": statistics.median(v["lags"]) if v["lags"] else None, "share": v["jp"] / v["n"], "n": v["n"]}
             for y, v in sorted(byy.items())]
    base = [{"key": "ing", "label": "有効成分", "label_en": "Active ingredient"}, {"key": "brand", "label": "海外の製品名", "label_en": "Brand (US/EU)"},
            {"key": "us", "label": "米国承認", "label_en": "US"}, {"key": "eu", "label": "欧州承認", "label_en": "EU"}]
    meth = ("米国FDA（Drugs@FDA、新薬承認申請・生物製剤承認申請の最初の承認）、欧州EMA（中央審査で承認された人用医薬品、ジェネリック・バイオシミラーを除く）、"
            "日本PMDA（新医薬品の承認品目一覧、2004年度以降）を、有効成分の英語一般名（塩・水和物などの表記を除く）で照合しました。"
            "対象は、米国か欧州で最初に承認されたのが2005年以降の成分です。ラグ＝日本の最初の承認日−米欧で早いほうの承認日。")
    meth_en = ("US (Drugs@FDA), EU (EMA EPAR list, excluding generics/biosimilars) and Japan (PMDA list of approved new drugs, FY2004+) were matched by "
               "normalized INN. Ingredients first approved in the US or EU from 2005. Lag = Japan first approval - earlier of US/EU.")
    R = [{"id": "lag", "tab": "遅れた年数", "tab_en": "Lag", "title": "日本の承認が海外より遅れた薬", "title_en": "Drugs approved later in Japan",
          "desc": "遅れが大きい順。", "rows": lag, "method": meth, "method_en": meth_en, "share_label": "ing", "share_value": "lag",
          "columns": base + [{"key": "jp", "label": "日本承認", "label_en": "Japan"}, {"key": "lag", "label": "遅れ（年）", "label_en": "Lag (years)", "type": "num", "fmt": "1", "bar": True}]},
         {"id": "missing", "tab": "日本で未承認", "tab_en": "Not in Japan", "title": "海外で承認されたのに、日本では新薬として承認されていない成分",
          "title_en": "Approved in the US/EU but not in Japan", "desc": "海外の承認から長い順（いわゆるドラッグロス）。開発中・申請中のものを含みます。",
          "rows": missing, "method": meth, "method_en": meth_en, "share_label": "ing", "share_value": "wait",
          "columns": base + [{"key": "wait", "label": "海外承認からの年数", "label_en": "Years waiting", "type": "num", "fmt": "1", "bar": True}]},
         {"id": "jpfirst", "tab": "日本が先", "tab_en": "Japan first", "title": "日本が米欧より先に承認した薬", "title_en": "Approved in Japan first",
          "rows": jpfirst, "method": meth, "method_en": meth_en, "share_label": "ing", "share_value": "lag",
          "columns": base + [{"key": "jp", "label": "日本承認", "label_en": "Japan"}, {"key": "lag", "label": "差（年）", "label_en": "Diff (years)", "type": "num", "fmt": "1"}]},
         {"id": "year", "tab": "年ごと", "tab_en": "By year", "title": "海外で最初に承認された年ごとの、日本の承認状況", "title_en": "Japan's approval by year of first approval abroad",
          "rows": years, "method": meth, "method_en": meth_en, "share_label": "year", "share_value": "share",
          "columns": [{"key": "year", "label": "米欧で最初の承認", "label_en": "First approval"}, {"key": "share", "label": "日本でも承認済みの割合", "label_en": "Also approved in Japan", "type": "num", "fmt": "pct", "bar": True},
                      {"key": "median", "label": "遅れの中央値（年）", "label_en": "Median lag (years)", "type": "num", "fmt": "1"}, {"key": "n", "label": "成分数", "label_en": "Ingredients", "type": "num"}]}]
    meta = {"data_period": "米欧の最初の承認 2005年〜",
            "headline": "米国か欧州で承認された新薬が日本で承認されるまで、中央値で%.1f年。日本ではまだ新薬として承認されていない成分が%d。" % (statistics.median(r["lag"] for r in lag), len(missing)),
            "headline_en": "Median delay for Japan to approve a new drug already approved in the US/EU: %.1f years. %d not approved in Japan." % (statistics.median(r["lag"] for r in lag), len(missing)),
            "stats": [{"label": "遅れの中央値", "label_en": "Median lag", "value": statistics.median(r["lag"] for r in lag), "fmt": "1", "unit": "年"},
                      {"label": "日本で未承認の成分", "label_en": "Not approved in Japan", "value": len(missing), "unit": "成分"},
                      {"label": "照合した成分", "label_en": "Ingredients", "value": len(lag) + len(missing) + len(jpfirst), "unit": "成分"}],
            "sources": [{"name": "Drugs@FDA（openFDA）", "org": "U.S. FDA", "url": "https://open.fda.gov/data/drugsfda/", "license": "CC0"},
                        {"name": "Medicines data (EPAR)", "org": "European Medicines Agency", "url": EMA_PAGE, "license": "出典明記で再利用可"},
                        {"name": "List of Approved Products (New Drugs)", "org": "PMDA", "url": PMDA_PAGE, "license": "出典明記で利用"}]}
    search = [{"n": r["ing"], "s": r["brand"], "k": [["日本", r.get("jp") or "未承認"], ["米国", r["us"] or "—"], ["欧州", r["eu"] or "—"]]} for r in lag + missing + jpfirst]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
