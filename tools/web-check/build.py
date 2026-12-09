# 官網產品內容檢查總表 -> 加密網頁
# usage: PAGE_PW=<密碼> python3 -I build.py <檢查總表.xlsx> <現有 web-check/index.html> <輸出 index.html>
# 密碼只從環境變數讀，不寫入任何檔案。
import sys, os, re, json, gzip, base64, datetime
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
xlsx, cur, out = sys.argv[1:4]
here = os.path.dirname(os.path.abspath(__file__))
pw = os.environ["PAGE_PW"].encode()
N = 600000
def kdf(salt): return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=N).derive(pw)
ws = openpyxl.load_workbook(xlsx).worksheets[0]
R = [[c.value for c in r] for r in ws.iter_rows()]
head = [str(x or "").strip() for x in R[1][:15]]
want = ["ID","產品名稱","分類","照片","單張DM","網頁DM","官網影片","社群","拍攝排程/狀態","YT影片1","YT影片2","Shorts1","Shorts2","缺項","產品頁"]
if head != want: sys.exit("ERR: 欄位和預期不同：%s" % head)
bcp = os.path.join(here, "barcodes.json")
bc = json.load(open(bcp, encoding="utf-8")) if os.path.exists(bcp) else {}
fix = json.load(open(os.path.join(here, "names_fix.json"), encoding="utf-8"))
s = lambda v: "" if v is None else str(v).strip()
rows = []
for r in R[2:]:
    if r[0] is None: continue
    try: pid = int(float(r[0]))
    except Exception: continue
    name = fix.get(str(pid), s(r[1])) if re.search("[�]|[淲紲残檨眬鞓ů]", s(r[1])) else s(r[1])
    marks = [s(x) for x in r[3:8]]
    sheet_bc = s(r[15]) if len(r) > 15 else ""
    if re.fullmatch(r"\d+\.0", sheet_bc): sheet_bc = sheet_bc[:-2]
    rows.append(dict(id=pid, n=name, bc=sheet_bc or bc.get(str(pid), ""), c=s(r[2]), p=marks[0], d1=marks[1], d2=marks[2], v=marks[3], so=marks[4],
                     st=s(r[8]).replace("未蛕理", "未處理"), y=[s(x) for x in r[9:13]],
                     miss=sum(1 for m in marks if m == "❌"), off=s(r[14]) == "已下架?"))
if len(rows) < 200: sys.exit("ERR: 只讀到 %d 項產品，少於 200，不產生" % len(rows))
bad = [x["id"] for x in rows if "�" in x["n"]]
m = re.search(r"(\d{4}-\d{2}-\d{2})", s(R[0][0]))
old_rows, old_scan = None, None
if os.path.exists(cur):
    t = open(cur, encoding="utf-8").read()
    me = re.search(r'var ENC=\{"s": ?"([^"]+)", ?"i": ?"([^"]+)", ?"n": ?(\d+)\};', t); mc = re.search(r'var CT="([A-Za-z0-9+/=]+)";', t)
    if me and mc:
        try:
            o = json.loads(gzip.decompress(AESGCM(kdf(base64.b64decode(me.group(1)))).decrypt(base64.b64decode(me.group(2)), base64.b64decode(mc.group(1)), None)))
            old_rows, old_scan = o.get("rows"), o.get("scanned")
        except Exception:
            sys.exit("ERR: 密碼解不開現有頁面")
scanned = m.group(1) if m else ""
same = old_rows == rows and old_scan == scanned
d = dict(rows=rows, scanned=scanned,
         built=datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).strftime("%Y-%m-%d %H:%M"))
salt, iv = os.urandom(16), os.urandom(12)
ct = AESGCM(kdf(salt)).encrypt(iv, gzip.compress(json.dumps(d, ensure_ascii=False, separators=(",", ":")).encode()), None)
b = lambda x: base64.b64encode(x).decode()
h = open(os.path.join(here, "template.html"), encoding="utf-8").read()
h = h.replace("__ENC__", json.dumps(dict(s=b(salt), i=b(iv), n=N))).replace("__CT__", b(ct))
assert os.environ["PAGE_PW"] not in h
open(out, "w", encoding="utf-8").write(h)
c = lambda k: sum(1 for x in rows if x[k] == "❌")
print("OK rows=%d scanned=%s changed=%s 缺照片=%d 缺單張DM=%d 缺網頁DM=%d 缺官網影片=%d 缺社群=%d 名稱仍亂碼ID=%s 沒有條碼=%d" % (len(rows), scanned, "no" if same else "yes", c("p"), c("d1"), c("d2"), c("v"), c("so"), bad, sum(1 for x in rows if not x["bc"])))
