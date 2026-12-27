"""檢查教育部統計處是否公布新學年度資料，通過檢查後才改寫 data/。

高級中等學校科別資料：{y}_base2.xlsx；國民中學校別資料：{y}_basej.xlsx（110 學年度部分為 .xls）
學校名錄（地址、電話、網址）：高中職 school/{y}/high.json；國中 opendata/j1_new.json
產生 students.csv（最新學年度）、history.csv（近五年三個年級合計）、schools.csv（學校聯絡資料）
任何一項檢查不通過，就保留原有資料並以失敗結束，網站不受影響。
"""
import csv, io, json, re, sys, time, urllib.error, urllib.request
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl
import xlrd

DATA = Path(__file__).resolve().parent.parent / "data"
BASE = "https://stats.moe.gov.tw/files/"
UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0 Safari/537.36"}
COUNTIES = ("苗栗縣", "臺中市", "彰化縣", "南投縣", "雲林縣")
PROG = {"A": "普通科", "B": "專業群科", "C": "進修部", "O": "綜合高中", "U": "實用技能學程"}
YEARS = 5  # 歷年趨勢的學年度數
HEAD = "學段,縣市,鄉鎮市區,學校代碼,學校,公私立,學制,群別,科別,本校對口系,對口類別,一年級男,一年級女,二年級男,二年級女,三年級男,三年級女,延修男,延修女,學生數".split(",")

# 本校各系的對口類別。要調整對口關係，改這裡；新增系別時，index.html 的 SYS 與 map 也要一起改。
SYS = {
    "長期照顧與管理系": ["照顧服務", "家政", "餐飲（管理、技術）"],
    "餐飲管理系": ["餐飲（管理、技術）", "烘焙", "食品加工", "觀光"],
    "車輛工程系": ["汽車（含汽車修護）", "機械相關科", "電機與控制"],
    "自動化工程系": ["機械相關科", "電機與控制"],
    "電機與資訊技術系": ["電機與控制", "電子與資訊"],
    "行銷與流通管理系": ["商業經營與貿易", "資料處理與電子商務", "餐飲（管理、技術）", "英語"],
    "休閒事業管理系": ["觀光", "休閒農業", "餐飲（管理、技術）", "商業經營與貿易"],
}


class NotPublished(Exception):
    pass


def kind(group, dept):
    exact = {"照顧服務科": "照顧服務", "家政科": "家政", "食品加工科": "食品加工", "食品加工": "食品加工", "食品科": "食品加工", "農業機械科": "機械相關科", "休閒農業科": "休閒農業", "應用英語科": "英語", "應用英語": "英語"}
    if dept in exact:
        return exact[dept]
    if group == "餐旅群" and "餐飲" in dept:
        return "餐飲（管理、技術）"
    if dept.startswith("烘焙"):
        return "烘焙"
    if group == "餐旅群":
        return "觀光"
    if group == "動力機械群":
        return "汽車（含汽車修護）"
    if group == "機械群":
        return "機械相關科"
    if group == "電機與電子群":
        return "電子與資訊" if dept in ("電子科", "資訊科", "微電腦修護科", "電子技術", "資訊技術") else "電機與控制"
    if dept in ("資料處理科", "電子商務科", "資訊應用", "商用資訊科", "多媒體技術科"):
        return "資料處理與電子商務"
    if group == "商業與管理群":
        return "商業經營與貿易"
    return ""


def fetch(path):
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(BASE + path, headers=UA), timeout=90) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                raise NotPublished(path)
            err = e
        except OSError as e:
            err = e
        time.sleep(15 * (i + 1))
    raise RuntimeError(f"下載失敗：{path}：{err}")


def table(blob, year, need):
    """讀第一個工作表，確認學年度與欄位名稱，逐列回傳 dict。"""
    if blob[:2] == b"PK":
        rows = list(openpyxl.load_workbook(io.BytesIO(blob), read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
    elif blob[:4] == b"\xd0\xcf\x11\xe0":
        w = xlrd.open_workbook(file_contents=blob).sheet_by_index(0)
        rows = [[int(c) if isinstance(c, float) and c.is_integer() else c for c in w.row_values(i)] for i in range(w.nrows)]
    else:
        raise RuntimeError("下載到的不是 Excel 檔")
    clean = lambda c: re.sub(r"\s", "", str(c or ""))
    at = next((i for i, r in enumerate(rows[:15]) if "學校代碼" in map(clean, r)), None)
    if at is None:
        raise RuntimeError("找不到標題列，官方檔案格式可能已改變")
    if not any(str(year) in clean(c) for r in rows[:at] for c in r):
        raise RuntimeError(f"檔案內沒有標示 {year} 學年度")
    head = [clean(c) for c in rows[at]]
    miss = [c for c in need if c not in head]
    if miss:
        raise RuntimeError(f"官方檔案缺少欄位：{miss}")
    for r in rows[at + 1:]:
        d = dict(zip(head, r))
        d["縣市名稱"] = clean(d["縣市名稱"]).replace("台中市", "臺中市")
        d["學校代碼"] = clean(d["學校代碼"]).zfill(6)
        if d["縣市名稱"] in COUNTIES:
            yield d


def num(v):
    s = str(v if v is not None else 0).replace(",", "").strip()
    return 0 if s in ("", "-", "－") else int(float(s))


def counts(d, cols):
    """六個年級性別欄 + 延修（含四年級）+ 總數；同時核對男女加總。"""
    v = [num(d[c]) for c in cols]
    m, f, n = num(d["男學生"]), num(d["女學生"]), num(d["學生數"])
    rest = [m - sum(v[0::2]), f - sum(v[1::2])]
    if m + f != n or min(rest) < 0 or min(v) < 0:
        raise RuntimeError(f"人數加總不符：{d['學校名稱']} {d.get('科系名稱', '')}")
    return v + rest + [n]


def parse(year, senior, junior, addresses, old_towns, towns):
    where = {}
    for a in json.loads(addresses.decode("utf-8-sig")):
        text = re.sub(r"\s", "", a.get("地址") or "").replace("台", "臺")
        hit = [t for t in towns if t[0] + t[1] in text]
        if hit:
            where[str(a["代碼"]).strip().zfill(6)] = hit[0][1]
    owner = lambda code: "私立" if code[2] == "1" else "公立"
    merged = {}
    g3 = ["一年級男", "一年級女", "二年級男", "二年級女", "三年級男", "三年級女"]
    for d in table(senior, year, ["縣市名稱", "學校名稱", "學程(等級)別", "群別名稱", "科系名稱", "學生數", "男學生", "女學生", *g3]):
        p = str(d["學程(等級)別"]).strip()
        if p == "J":
            continue
        if p not in PROG:
            raise RuntimeError(f"出現新的學程代碼：{p} {d['學程(等級)名稱']}")
        v = counts(d, g3)
        if not v[-1]:
            continue
        code, name = d["學校代碼"], str(d["學校名稱"]).strip()
        group, dept = str(d["群別名稱"] or "").strip(), str(d["科系名稱"]).strip()
        town = where.get(code) or old_towns.get(code)
        if not town:
            raise RuntimeError(f"查不到學校所在鄉鎮市區：{code} {name}")
        k = (code, p, group, dept)
        if k in merged:
            merged[k][11:] = [a + b for a, b in zip(merged[k][11:], v)]
        else:
            c = kind(group, dept)
            merged[k] = ["高中職", d["縣市名稱"], town, code, name, owner(code), PROG[p], group, dept, "、".join(s for s, ks in SYS.items() if c in ks), c, *v]
    out = list(merged.values())
    g9 = ["7年級男", "7年級女", "8年級男", "8年級女", "9年級男", "9年級女"]
    for d in table(junior, year, ["縣市名稱", "鄉鎮市區", "學校名稱", "學生數", "男學生", "女學生", *g9]):
        v = counts(d, g9)
        if v[-1]:
            code = d["學校代碼"]
            out.append(["國中", d["縣市名稱"], str(d["鄉鎮市區"]).strip().replace("台", "臺"), code, str(d["學校名稱"]).strip(), owner(code), "國中部", "", "", "", "", *v])
    bad = {(r[1], r[2]) for r in out} - towns
    if bad:
        raise RuntimeError(f"地圖沒有這些鄉鎮市區：{bad}")
    return out


def summary(rows):
    s = defaultdict(lambda: [set(), 0])
    for r in rows:
        k = (r[0], r[1])
        s[k][0].add(r[3])
        s[k][1] += int(r[-1])
    return {k: (len(a), n) for k, (a, n) in s.items()}


def compare(old, new):
    """與現有資料相比，各縣市校數或人數變動超過 15% 就視為異常。"""
    a, b = summary(old), summary(new)
    for lv in ("高中職", "國中"):
        for c in COUNTIES:
            if (lv, c) not in b:
                raise RuntimeError(f"新資料缺少{c}{lv}")
            for what, x, y in zip(("校數", "人數"), a.get((lv, c), b[lv, c]), b[lv, c]):
                if abs(y - x) > max(2, x * 0.15):
                    raise RuntimeError(f"{c}{lv}{what}變動過大：{x} → {y}")


def fetch_any(*paths):
    """依序嘗試多個檔名，全部不存在才視為尚未公布。"""
    for p in paths[:-1]:
        try:
            return fetch(p)
        except NotPublished:
            pass
    return fetch(paths[-1])


def files_of(y):
    return [fetch_any(f"detail/{y}/{y}_{n}.xlsx", f"detail/{y}/{y}_{n}.xls") for n in ("base2", "basej")] + [fetch_any(f"school/{y}/high.json", f"school/{y}/{y}_high.json")]


def read_csv(name):
    p = DATA / name
    if not p.exists():
        return []
    with open(p, encoding="utf-8", newline="") as f:
        return list(csv.reader(f))


def write_csv(name, rows):
    """內容有變才改寫，回傳是否改寫。"""
    rows = [[str(c) for c in r] for r in rows]
    if rows == read_csv(name):
        return False
    with open(DATA / name, "w", encoding="utf-8", newline="") as f:
        csv.writer(f, lineterminator="\r\n").writerows(rows)
    return True


HKEY = ["學段", "縣市", "鄉鎮市區", "學校代碼", "學制", "群別", "科別", "對口類別"]


def history(year, current, old, get):
    """近五年各校各科三個年級合計。已有的學年度沿用，缺少的學年度才呼叫 get(學年度) 下載。"""
    years = [str(y) for y in range(year - YEARS + 1, year + 1)]
    have = old[0][len(HKEY):] if old else []
    town, table_ = {(r[0], r[3]): (r[1], r[2]) for r in current}, defaultdict(lambda: defaultdict(int))

    def add(y, lv, county, area, code, prog, group, dept, n):
        if n:
            place = town.setdefault((lv, code), (county, area))
            table_[(lv, *place, code, prog, group, dept, kind(group, dept) if lv == "高中職" else "")][y] += n

    for y in reversed(years):  # 由新到舊，學校所在地以最近一年為準
        if y == str(year):
            rows = current
        elif y in have:
            at = len(HKEY) + have.index(y)
            for r in old[1:]:
                add(y, *r[:7], int(r[at]))
            continue
        else:
            rows = get(int(y))
        for r in rows:
            add(y, r[0], r[1], r[2], r[3], r[6], r[7], r[8], sum(int(c) for c in r[11:17]))
    return [[*HKEY, *years], *([*k, *(v[y] for y in years)] for k, v in sorted(table_.items()))]


def directory(senior, junior, current):
    """學校地址、電話、網址；國中名錄含多個學年度，取最近一年。高中附設國中部沿用高中資料。"""
    s = lambda v: str(v or "").strip()
    d = {}
    for a in sorted(junior, key=lambda a: int(a["學年度"])) + senior:
        d[s(a["代碼"]).zfill(6)] = a
    out = [["學校代碼", "地址", "電話", "網址"]]
    for code in sorted({r[3] for r in current}):
        a = d.get(code)
        if a:
            url = s(a.get("網址"))
            if url and not re.match(r"https?://", url):
                url = "http://" + url
            out.append([code, re.sub(r"^\[\d+\]", "", re.sub(r"\s", "", s(a.get("地址")))), s(a.get("電話")), url if re.fullmatch(r"https?://[^\s\"'<>]+", url) else ""])
    return out


def main():
    now = datetime.now(timezone(timedelta(hours=8)))
    status = json.loads((DATA / "status.json").read_text("utf-8"))
    towns = {(t["county"], t["town"]) for t in json.loads((DATA / "towns.json").read_text("utf-8"))}
    old = read_csv("students.csv")[1:]
    old_towns = {r[3]: r[2] for r in old if r[0] == "高中職"}
    files = None
    for y in range(now.year - 1911, status["year"] - 1, -1):
        try:
            files = files_of(y)
            break
        except NotPublished as e:
            print(f"{y} 學年度尚未公布（{e}）")
    if not files:
        raise RuntimeError("找不到任何學年度的官方檔案")
    new = parse(y, *files, old_towns, towns)
    compare(old, new)
    area = {**old_towns, **{r[3]: r[2] for r in new if r[0] == "高中職"}}
    hist = history(y, new, read_csv("history.csv"), lambda k: parse(k, *files_of(k), area, towns))
    changed = [write_csv("students.csv", [HEAD, *new]), write_csv("history.csv", hist)]
    try:  # 名錄只影響聯絡資料，抓不到時沿用舊檔，不影響人數更新
        load = lambda b: json.loads(b.decode("utf-8-sig"))
        senior = load(fetch_any(*(f"school/{k}/high.json" for k in range(now.year - 1911, y - 1, -1))))
        book = directory(senior, load(fetch("opendata/j1_new.json")), new)
        total = len({r[3] for r in new})
        if len(book) - 1 < total * 0.95:
            raise RuntimeError(f"名錄只對到 {len(book) - 1}／{total} 校")
        changed.append(write_csv("schools.csv", book))
        print(f"學校名錄：{len(book) - 1}／{total} 校")
    except Exception as e:
        print(f"::warning::學校名錄沒有更新：{e}")
    if any(changed):
        status["updated"] = f"{now:%F}"
    status.update(year=y, checked=f"{now:%F}")
    (DATA / "status.json").write_text(json.dumps(status, ensure_ascii=False, indent=1) + "\n", "utf-8")
    print(f"{y} 學年度：{len(new)} 列，{'已更新' if any(changed) else '資料沒有變動'}")
    for k, v in summary(new).items():
        print(*k, "校數", v[0], "人數", f"{v[1]:,}")
    for lv in ("高中職", "國中"):
        for c in COUNTIES:
            print("歷年", lv, c, *(f"{a}:{sum(int(r[len(HKEY) + i]) for r in hist[1:] if r[0] == lv and r[1] == c):,}" for i, a in enumerate(hist[0][len(HKEY):])))


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"::error::{e}（保留原有資料）")
        sys.exit(1)
