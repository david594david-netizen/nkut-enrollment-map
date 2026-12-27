import urllib.request,json,io,re,openpyxl
UA={"User-Agent":"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0 Safari/537.36"}
B="https://stats.moe.gov.tw/files/"
def g(u):
    try:
        with urllib.request.urlopen(urllib.request.Request(u,headers=UA),timeout=60) as r: return r.read()
    except Exception as e: print("X",u,e)
for y in range(108,116):
    for s in ("base2","basej"):
        for ext in ("xlsx","xls"):
            b=g(f"{B}detail/{y}/{y}_{s}.{ext}")
            if not b: continue
            print("OK",y,s,ext,len(b),b[:2])
            if b[:2]==b"PK":
                w=openpyxl.load_workbook(io.BytesIO(b),read_only=True,data_only=True).worksheets[0]
                R=list(w.iter_rows(values_only=True))
                for r in R[:6]: print("  ",[re.sub(r"\s","",str(c)) for c in r if c is not None])
                print("  rows",len(R))
            break
for y in (115,114):
    for n in ("high","j1","junior","j1_new","jhigh","jun","middle"):
        b=g(f"{B}school/{y}/{n}.json")
        if b:
            try: d=json.loads(b.decode("utf-8-sig")); print("DIR",y,n,len(d),d[:2])
            except Exception as e: print("DIR?",y,n,b[:200])
for i in (6088,6089,6087):
    b=g(f"https://data.gov.tw/dataset/{i}")
    if b:
        t=b.decode("utf-8","ignore"); print(i,re.findall(r"<title>(.*?)</title>",t)[:1],sorted(set(re.findall(r"stats\.moe\.gov\.tw[^\"\\ <]*",t.replace("\\u002F","/").replace("\\/","/"))))[-12:])
