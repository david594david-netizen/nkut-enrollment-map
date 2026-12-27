import urllib.request,json,re,xlrd
UA={"User-Agent":"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0 Safari/537.36"}
B="https://stats.moe.gov.tw/files/"
def g(u):
    try:
        with urllib.request.urlopen(urllib.request.Request(B+u,headers=UA),timeout=60) as r: return r.read()
    except Exception as e: print("X",u,e)
d=json.loads(g("opendata/j1_new.json").decode("utf-8-sig")); print("DIR j1",len(d),d[:2])
C=("苗栗","臺中","台中","彰化","南投","雲林")
import collections
print("DIR n",collections.Counter(next((c for c in C if c in str(x)),"") for x in d))
for u in ("detail/110/110_base2.xls","detail/109/109_basej.xls"):
    w=xlrd.open_workbook(file_contents=g(u)).sheet_by_index(0)
    print("OK",u,w.nrows)
    for i in range(5): print("  ",[c for c in w.row_values(i) if c!=""])
for y in (110,111,112,113,115):
    for n in ("high","%d_high"%y):
        b=g(f"school/{y}/{n}.json")
        if b:
            try: q=json.loads(b.decode("utf-8-sig"));print("DIR",y,n,len(q),q[0])
            except Exception as e: print("DIR bad",y,n,e,b[:80])
h=json.loads(g("school/115/high.json").decode("utf-8-sig"))
for x in h:
    if any(c in x["縣市名稱"] for c in C) and (not x["網址"] or not x["電話"] or not x["網址"].startswith("http")): print("DIR gap",x)
