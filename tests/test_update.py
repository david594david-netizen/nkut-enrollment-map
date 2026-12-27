"""用小型假檔案測試解析與檢查。"""
import csv, io, json, sys
from pathlib import Path
import openpyxl
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import update_data as u

def book(title, head, rows):
    wb = openpyxl.Workbook()
    for r in [[title], ["115 學年度 SY2026-2027"], head, *rows]:
        wb.active.append(r)
    b = io.BytesIO(); wb.save(b); return b.getvalue()

G = "一年級男,一年級女,二年級男,二年級女,三年級男,三年級女".split(",")
SH = ["縣市代碼", "縣市名稱", "學校代碼", "學校名稱", "學程(等級)別", "學程(等級)名稱", "群別名稱", "科系名稱", "學生數", "男學生", "女學生", *G]
JH = ["縣市代碼", "縣市名稱", "鄉鎮市區", "學校代碼", "學校名稱", "學生數", "男學生", "女學生", *[f"{n}年級{s}" for n in (7, 8, 9) for s in "男女"]]
row = lambda total=22: ["08", "南投縣", 80406, "國立草屯商工", "B", "專業群科", "機械群", "機械科", total, 12, 10, 3, 3, 4, 3, 4, 4]
jun = book("國中", JH, [["08", "南投縣", "草屯鎮", "084508", "縣立草屯國中", 21, 11, 10, 4, 3, 4, 3, 3, 4]])
addr = json.dumps([{"代碼": "80406", "地址": "[542]南投縣草屯鎮墩煌路3段188號"}]).encode()
towns = {("南投縣", "草屯鎮")}

out = u.parse(115, book("高中", SH, [row(), row()]), jun, addr, {}, towns)
assert len(out) == 2 and out[0][2:5] == ["草屯鎮", "080406", "國立草屯商工"]
assert out[0][9:] == ["車輛工程系、自動化工程系", "機械相關科", 6, 6, 8, 6, 8, 8, 2, 0, 44], out[0]
assert out[1][-1] == 21

def fails(f):
    try: f()
    except RuntimeError: return
    raise AssertionError("應該要擋下異常資料")
fails(lambda: u.parse(115, book("高中", SH, [row(99)]), jun, addr, {}, towns))
fails(lambda: u.parse(116, book("高中", SH, [row()]), jun, addr, {}, towns))
fails(lambda: u.parse(115, b"<html>", jun, addr, {}, towns))
fails(lambda: u.parse(115, book("高中", SH[:-1], [row()]), jun, addr, {}, towns))

cur = list(csv.reader(open(ROOT / "data/students.csv", encoding="utf-8", newline="")))
assert cur[0] == u.HEAD
full = u.COUNTIES
u.COUNTIES = tuple(c for c in full if any(r[1] == c for r in cur[1:]))  # 剛加入的縣市可能還沒有資料
u.compare(cur[1:], cur[1:])
fails(lambda: u.compare(cur[1:], cur[1:400]))
u.COUNTIES = full
assert {(t["county"]) for t in json.load(open(ROOT / "data/towns.json", encoding="utf-8"))} == set(full)
for r in cur[1:]:
    if r[0] == "高中職":
        k = u.kind(r[7], r[8]); assert r[10] == k and r[9] == "、".join(s for s, v in u.SYS.items() if k in v), r

# 歷年趨勢：沿用已有學年度，只下載缺少的，超過五年的不再保留
asked = []
def get(y): asked.append(y); return out
h = u.history(115, out, [], get)
assert asked == [114, 113, 112, 111] and h[0][8:] == ["111", "112", "113", "114", "115"], h[0]
assert [r[8:] for r in h[1:] if r[0] == "高中職"] == [[42] * 5]
asked.clear(); h2 = u.history(116, out, [[str(c) for c in r] for r in h], get)
assert asked == [] and h2[0][8:] == ["112", "113", "114", "115", "116"] and [r[8:] for r in h2[1:]] == [r[8:] for r in h[1:]]
d = u.directory([{"代碼": "80406", "地址": "[542]南投縣草屯鎮墩煌路3段188號", "電話": "049", "網址": "www.a.tw"}], [{"學年度": y, "代碼": "084508", "地址": str(y), "電話": "", "網址": "javascript:x"} for y in ("114", "104")], out)
assert d[1:] == [["080406", "南投縣草屯鎮墩煌路3段188號", "049", "http://www.a.tw"], ["084508", "114", "", "http://javascript:x"]], d
print("測試通過")
