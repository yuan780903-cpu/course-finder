#!/usr/bin/env python3
"""職訓課程抓取＋合併腳本（第一步）

來源：勞動部開放資料（免費、免金鑰、每月更新）
  1. 產業人才投資方案課程      data.gov.tw/dataset/59296
  2. 分署自辦在職訓練課程      data.gov.tw/dataset/6614
  3. 職業訓練課程資訊（職前）  data.gov.tw/dataset/6060
  4. 台灣就業通職缺清單（對照就業前景） data.gov.tw/dataset/44062

輸出：
  data/courses.json  網站讀的統一格式課程檔
  data/courses.csv   同內容，給 Excel 檢查用

用法：python3 scripts/fetch_courses.py
"""
import csv
import html
import json
import re
import sys
import statistics
import urllib.request
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
TW = timezone(timedelta(hours=8))  # GitHub 主機是 UTC，日期一律用台灣時間
TODAY = datetime.now(TW).date()

SOURCES = {
    "ojt_invest": {
        "name": "產業人才投資方案",
        "dataset": "https://data.gov.tw/dataset/59296",
        "url": "https://apiservice.mol.gov.tw/OdService/download/A17000000J-030190-Zee",
    },
    "ojt_branch": {
        "name": "分署自辦在職訓練",
        "dataset": "https://data.gov.tw/dataset/6614",
        "url": "https://apiservice.mol.gov.tw/OdService/download/A17000000J-020009-ZAc",
    },
    "pre_job": {
        "name": "職前訓練",
        "dataset": "https://data.gov.tw/dataset/6060",
        "url": "https://apiservice.mol.gov.tw/OdService/download/A17000000J-000007-eqj",
    },
}

# 課程主題：依課程名稱關鍵字歸類，一門課可屬多個主題
THEMES = [
    ("AI／生成式AI", r"AI|人工智慧|生成式|ChatGPT|GPT|機器學習|深度學習|大語言|LLM|Copilot|AIGC"),
    ("程式開發", r"Python|Java|程式|軟體|APP|App|網頁|前端|後端|全端|C\#|C\+\+|PHP|資料庫|SQL|雲端|資安|網路工程|Linux|系統開發|網路規劃|網路架設|網路安全|通信|光纖"),
    ("數據分析／Excel", r"數據|大數據|資料分析|Excel|EXCEL|Power ?BI|商業智慧|統計|Tableau"),
    ("設計／繪圖／建模", r"設計|繪圖|製圖|AutoCAD|CAD|3D|建模|SolidWorks|Revit|BIM|插畫|Illustrator|Photoshop|UI|UX|Figma|室內|多媒體|特效|後製|圖文|繪畫|包膜"),
    ("行銷／影音／電商", r"行銷|影音|影片|剪輯|直播|電商|社群|廣告|攝影|品牌|Canva|短影音|網紅|SEO|文案|拍攝|影像"),
    ("PLC／自動化／機器人", r"PLC|自動化|機器人|機電|機械手臂|智慧製造|工業4|感測|物聯網|IoT|自動控制"),
    ("CNC／機械／銲接", r"CNC|數控|機械|銑床|車床|銲|焊|模具|鈑金|加工|精密"),
    ("水電／配線／冷凍空調", r"水電|配線|配管|冷凍|空調|電工|電機|室內配線|工業配線|消防|弱電"),
    ("半導體／電子", r"半導體|電子|晶片|IC|電路|PCB|光電|封裝|製程"),
    ("淨零／綠能", r"淨零|碳|綠能|太陽能|再生能源|ESG|永續|節能|儲能|電動車|氫能|溫室氣體"),
    ("汽機車／維修", r"汽車|機車|車輛|維修|修護|引擎|電動機車"),
    ("餐飲／烘焙", r"餐飲|烘焙|料理|廚|西點|中餐|西餐|咖啡|調酒|飲料|麵包|蛋糕|烹調|食品|點心|伴手禮|麵食|小吃|中式|麵點|酒"),
    ("美容／美髮／按摩", r"美容|美髮|美甲|美睫|按摩|芳療|彩妝|造型|紋繡|SPA|快剪|剪髮|經絡|延甲|指甲|護膚|推拿|整復|髮型|精油|保養品"),
    ("照顧服務／長照", r"照顧|照服|長照|居家|保母|托育|看護|護理|銀髮|高齡|體能|健身|運動|教練|舞"),
    ("財會／人資／勞動法令", r"會計|財務|稅|記帳|人資|人力資源|勞動|法令|法規|薪資|出納|審計|金融|理財|保險|不動產|房地產|地政|估價|傳承|信託|勞基法|勞資|爭議"),
    ("語文", r"英文|英語|日文|日語|韓文|韓語|越南|泰語|語文|華語|多益|TOEIC|翻譯|西班牙|法語|法文|德語|德文"),
    ("無人機／重機具操作", r"無人機|挖掘機|鍋爐|堆高機|起重|吊掛|重機"),
    ("農業／園藝", r"農|園藝|花藝|花卉|植栽|景觀|造園|畜牧|水產|茶|有機|果樹|食農|蔬菜|蔬果|栽植|栽培"),
    ("職安／品管／物流", r"職業安全|安全衛生|職安|品管|品保|品質|ISO|物流|倉儲|堆高機|起重|採購|供應鏈|生產管理"),
    ("營建／木工／室內裝修", r"木工|木作|裝修|營建|營造|測量|泥作|油漆|家具|建築|土木"),
    ("手作工藝／服裝", r"金工|珠寶|寶石|寶玉石|首飾|飾品|拼布|服飾|服裝|縫紉|皮件|皮革|工藝|陶|編織|手工皂|染織|針車"),
    ("觀光旅遊／導覽", r"旅遊|導覽|觀光|領隊|導遊|旅館|飯店|民宿|休閒"),
    ("辦公／管理", r"辦公|文書|專案管理|管理|領導|主管|行政|秘書|簡報|溝通|講師|談判|協商|表達|口語|問題分析|精實|TTQS|神秘客|防災"),
]
THEME_RE = [(name, re.compile(pat)) for name, pat in THEMES]

# 職缺對照用：課程主題關鍵字之外，再補職缺名稱常見的說法
JOB_EXTRA = {
    "行銷／影音／電商": r"業務|國貿|專櫃|門市|賣場|企劃|編輯|記者|節目|視聽",
    "設計／繪圖／建模": r"美編",
    "照顧服務／長照": r"教保|幼教|托育|保母|社工",
    "職安／品管／物流": r"倉管|司機|搬運|快遞|外務|貨運|押匯|報關",
    "營建／木工／室內裝修": r"工地|監工|工務|粗工",
    "程式開發": r"資訊",
    "淨零／綠能": r"環境工程|環保",
    "觀光旅遊／導覽": r"房務|櫃檯",
}
JOB_RE = [(n, re.compile(p + ("|" + JOB_EXTRA[n] if n in JOB_EXTRA else ""))) for n, p in THEMES]
JOB_API = "https://free.taiwanjobs.gov.tw/webservice_taipei/Webservice.ashx?jobno={:02d}&count=1000"


def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 course-finder"})
    with urllib.request.urlopen(req, timeout=90) as r:
        raw = r.read()
    data = json.loads(raw.decode("utf-8-sig"))
    if isinstance(data, dict):  # 保險：有些資料包在物件裡
        data = next((v for v in data.values() if isinstance(v, list)), [])
    return data


def d8(s):
    """20270123 → 2027-01-23"""
    s = (s or "").strip()
    if re.fullmatch(r"\d{8}", s):
        return f"{s[:4]}-{s[4:6]}-{s[6:]}"
    return ""


def dslash(s):
    """2025/8/18 或 2025/08/18 00:00:00 → 2025-08-18"""
    m = re.search(r"(\d{4})/(\d{1,2})/(\d{1,2})", s or "")
    return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else ""


def drange(s):
    a, _, b = (s or "").partition("~")
    return dslash(a), dslash(b)


def fees(s):
    """學員負擔：1840;政府負擔：3061 → (1840, 3061)"""
    def grab(key):
        m = re.search(key + r"[：:]\s*([\d.]+)", s or "")
        return round(float(m.group(1))) if m else None
    return grab("學員負擔"), grab("政府負擔")


def num(s):
    try:
        return round(float(str(s).strip()))
    except (TypeError, ValueError):
        return None


def clean_text(s, limit=400):
    s = html.unescape(s or "").replace("^", "\n").replace("\t", " ")
    s = re.sub(r"\n\s*\n+", "\n", s).strip()
    return s[:limit] + ("…" if len(s) > limit else "")


def city_norm(s):
    s = (s or "").strip().replace("台", "臺")
    return s


def period_norm(s):
    s = s or ""
    if "假日" in s and "晚" in s:
        return "晚上及假日"
    if "假日" in s:
        return "假日"
    if "晚" in s:
        return "晚上"
    if "日間" in s or "白天" in s:
        return "平日日間"
    return s or ""


def themes_of(name):
    tags = [n for n, rx in THEME_RE if rx.search(name)]
    return tags or ["其他"]


def from_invest(r):
    start = d8(r.get("開訓日期"))
    code = (r.get("課程代碼") or "").strip()
    total = num(r.get("每人訓練費用"))
    # 產投資料沒有報名期間：依規定「開訓前約 30 天開放報名」推估
    s_start = s_end = ""
    if start:
        sd = date.fromisoformat(start)
        s_start = (sd - timedelta(days=30)).isoformat()
        s_end = (sd - timedelta(days=1)).isoformat()
    return {
        "src": "ojt_invest",
        "code": code,
        "name": (r.get("課程名稱") or "").strip(),
        "plan": "產業人才投資方案",
        "target": "在職",
        "unit": (r.get("訓練單位名稱") or "").strip(),
        "city": city_norm(r.get("縣市別辦訓地")),
        "address": "",
        "start": start,
        "end": d8(r.get("結訓日期")),
        "signup_start": s_start,
        "signup_end": s_end,
        "signup_est": True,
        "exam": "",
        "hours": num(r.get("訓練時數")),
        "seats": num(r.get("訓練人次")),
        "fee_total": total,
        "fee_self": None,   # 依身分補助 80%／100%，網頁端試算
        "fee_gov": None,
        "period": "",
        "url": f"https://ojt.wda.gov.tw/ClassSearch/Detail?PlanType=1&OCID={code}" if code else "",
        "content": "",
        "contact": "",
    }


def from_branch(r):
    code = (r.get("課程代碼") or "").strip()
    self_fee, gov_fee = fees(r.get("負擔費用"))
    total = (self_fee or 0) + (gov_fee or 0) if self_fee is not None or gov_fee is not None else None
    name = (r.get("課程名稱") or "").strip()
    term = (r.get("期別") or "").strip()
    return {
        "src": "ojt_branch",
        "code": code,
        "name": name + (f"（第{term}期）" if term and "期" not in name else ""),
        "plan": "分署自辦在職訓練",
        "target": "在職",
        "unit": (r.get("辦理單位") or "").strip(),
        "city": city_norm(r.get("訓練地點")),
        "address": "",
        "start": d8(r.get("開訓日期")),
        "end": d8(r.get("結訓日期")),
        "signup_start": d8(r.get("報名開始日")),
        "signup_end": d8(r.get("報名結束日")),
        "signup_est": False,
        "exam": d8(r.get("甄試日期")),
        "hours": num(r.get("訓練時數")),
        "seats": None,
        "fee_total": total,
        "fee_self": self_fee,
        "fee_gov": gov_fee,
        "period": period_norm(r.get("訓練時段")),
        "url": f"https://ojt.wda.gov.tw/ClassSearch/Detail?PlanType=2&OCID={code}" if code else "",
        "content": clean_text(r.get("課程內容")),
        "contact": "",
    }


def from_prejob(r):
    start, end = drange(r.get("訓練期間"))
    s_start, s_end = drange(r.get("報名期間"))
    self_fee, gov_fee = fees(r.get("經費"))
    total = (self_fee or 0) + (gov_fee or 0) if self_fee is not None or gov_fee is not None else None
    addr = "".join(x.strip() for x in (r.get("訓練縣市"), r.get("訓練區域"), r.get("訓練地址")) if x)
    return {
        "src": "pre_job",
        "code": (r.get("課程編號") or "").strip(),
        "name": (r.get("課程名稱") or "").strip(),
        "plan": "職前訓練",
        "target": "職前",
        "unit": (r.get("訓練單位名稱") or "").strip(),
        "city": city_norm(r.get("訓練縣市")),
        "address": city_norm(addr),
        "start": start,
        "end": end,
        "signup_start": s_start,
        "signup_end": s_end,
        "signup_est": False,
        "exam": dslash(r.get("甄試日期")),
        "hours": num(r.get("訓練時數")),
        "seats": None,
        "fee_total": total,
        "fee_self": self_fee,
        "fee_gov": gov_fee,
        "period": period_norm(r.get("訓練時段")),
        "url": (r.get("網址") or "").strip(),
        "content": clean_text(r.get("課程內容")),
        "contact": (r.get("聯絡方式") or "").strip(),
    }


CONVERT = {"ojt_invest": from_invest, "ojt_branch": from_branch, "pre_job": from_prejob}


def status_of(c):
    """報名狀態（以今天為準）；網頁端也會重算一次"""
    t = TODAY.isoformat()
    if c["start"] and c["start"] <= t:
        return "已開訓"
    if c["signup_start"] and t < c["signup_start"]:
        return "尚未開放報名"
    if c["signup_end"] and t > c["signup_end"]:
        return "報名已截止"
    if c["signup_start"]:
        return "開放報名中"
    return "未註明"


def fetch_jobs_category(code):
    """依職務大類別（兩碼）抓職缺；每次上限 1000 筆"""
    req = urllib.request.Request(JOB_API.format(code), headers={"User-Agent": "Mozilla/5.0 course-finder"})
    with urllib.request.urlopen(req, timeout=90) as r:
        text = r.read().decode("utf-8", "ignore")
    rows = []
    for blk in re.findall(r"<Data>(.*?)</Data>", text, re.S):
        def g(tag):
            m = re.search(r"<" + tag + r"[^>]*><!\[CDATA\[(.*?)\]\]>", blk, re.S)
            return m.group(1).strip() if m else ""
        rows.append({"occu": g("OCCU_DESC"), "n2": g("CJOB_NAME2"), "person": g("JOB_PERSON"),
                     "lo": g("NT_L"), "sal": g("SALARYCD")})
    return code, rows


def build_jobs():
    """台灣就業通刊登中職缺 → 依課程主題統計（職缺數、需求人數、月薪下限中位數、常見職務）"""
    rows, capped, failed = [], [], []
    with ThreadPoolExecutor(6) as ex:
        for code, part in ex.map(lambda c: _safe(fetch_jobs_category, c), range(1, 31)):
            if part is False:
                failed.append(code)
                continue
            rows += part
            if len(part) >= 1000:
                capped.append(code)
    if failed or not rows:
        # 少一類數字就失真，寧可沿用上一版
        print(f"✗ 職缺類別 {failed} 重試後仍失敗，本次不更新職缺統計", file=sys.stderr)
        return None
    cnt, persons, sal, titles = Counter(), Counter(), defaultdict(list), defaultdict(Counter)
    for r in rows:
        text = r["occu"] + " " + r["n2"]
        for name, rx in JOB_RE:
            if rx.search(text):
                cnt[name] += 1
                persons[name] += int(r["person"]) if r["person"].isdigit() else 1
                titles[name][r["n2"] or r["occu"]] += 1
                if r["sal"] == "月薪" and r["lo"].isdigit() and int(r["lo"]) >= 20000:
                    sal[name].append(int(r["lo"]))
    themes = {
        n: {
            "jobs": cnt[n],
            "persons": persons[n],
            "salary": int(statistics.median(sal[n])) if len(sal[n]) >= 3 else None,
            "top": [t for t, _ in titles[n].most_common(3)],
        }
        for n in cnt
    }
    print(f"✓ 職缺清單：{len(rows)} 筆，對到主題 {sum(1 for r in rows if any(rx.search(r['occu'] + ' ' + r['n2']) for _, rx in JOB_RE))} 筆"
          + (f"（第 {capped} 類達 1000 筆上限，數量偏低）" if capped else ""))
    return {
        "total": len(rows),
        "capped": capped,
        "source": "台灣就業通網站職缺清單",
        "dataset": "https://data.gov.tw/dataset/44062",
        "themes": themes,
    }


def _safe(fn, arg, tries=3):
    """網路偶爾中斷（IncompleteRead 等），最多重試 3 次"""
    import time
    for i in range(tries):
        try:
            return fn(arg)
        except Exception as e:
            print(f"  ! 職缺類別 {arg:02d} 第 {i + 1} 次失敗：{e}", file=sys.stderr)
            time.sleep(3 * (i + 1))
    return arg, False  # False＝重試後仍失敗（None 才是正常的「沒有這類」）


def main():
    DATA.mkdir(exist_ok=True)
    courses, seen, report = [], set(), []
    for key, meta in SOURCES.items():
        try:
            rows = fetch(meta["url"])
        except Exception as e:  # 單一來源失敗不影響其他來源
            print(f"✗ {meta['name']} 抓取失敗：{e}", file=sys.stderr)
            report.append({"src": key, "name": meta["name"], "raw": 0, "kept": 0, "error": str(e)})
            continue
        kept = 0
        for r in rows:
            c = CONVERT[key](r)
            if not c["name"] or not c["start"]:
                continue
            if c["end"] and c["end"] < TODAY.isoformat():  # 已結訓的不要
                continue
            uid = f"{key}:{c['code']}:{c['start']}"
            if uid in seen:
                continue
            seen.add(uid)
            c["id"] = uid
            c["themes"] = themes_of(c["name"])
            c["status"] = status_of(c)
            courses.append(c)
            kept += 1
        report.append({"src": key, "name": meta["name"], "raw": len(rows), "kept": kept})
        print(f"✓ {meta['name']}：原始 {len(rows)} 筆，保留 {kept} 筆")

    # 任一課程來源失敗就整批不寫，保留上一版（避免網站突然少一大塊課程）
    failed = [r["name"] for r in report if r.get("error")]
    if failed or not courses:
        print(f"✗ 來源失敗（{'、'.join(failed) or '全部'}），保留舊檔不覆蓋", file=sys.stderr)
        sys.exit(1)

    jobs = build_jobs()
    if jobs is None:  # 職缺抓不到就沿用上一版統計
        try:
            jobs = json.loads((DATA / "courses.json").read_text(encoding="utf-8")).get("jobs")
            print("  沿用上一版職缺統計")
        except Exception:
            jobs = None

    courses.sort(key=lambda c: (c["start"], c["name"]))
    out = {
        "updated": datetime.now(TW).strftime("%Y-%m-%d %H:%M"),
        "count": len(courses),
        "sources": [
            {**{k: v for k, v in SOURCES[r["src"]].items() if k != "url"}, **r} for r in report
        ],
        "jobs": jobs,
        "courses": courses,
    }
    payload = json.dumps(out, ensure_ascii=False, separators=(",", ":"))
    (DATA / "courses.json").write_text(payload, encoding="utf-8")
    # 同內容包成 JS，網頁用 <script> 載入：本機雙擊 index.html 也能開（file:// 不能 fetch）
    (DATA / "courses.js").write_text("window.COURSE_DATA=" + payload + ";\n", encoding="utf-8")

    cols = ["plan", "target", "name", "unit", "city", "address", "signup_start", "signup_end", "signup_est",
            "start", "end", "exam", "hours", "seats", "fee_total", "fee_self", "fee_gov", "period",
            "status", "themes", "url", "contact"]
    with open(DATA / "courses.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for c in courses:
            w.writerow(["、".join(c[k]) if k == "themes" else c[k] for k in cols])

    print(f"\n合計 {len(courses)} 筆 → {DATA/'courses.json'}")


if __name__ == "__main__":
    main()
