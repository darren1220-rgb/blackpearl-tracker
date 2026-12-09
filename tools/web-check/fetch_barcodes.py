# 從官網產品頁抓「品號」（商品條碼），補進 barcodes.json。只抓 json 裡還沒有的產品編號。
# usage: python3 -I fetch_barcodes.py <檢查總表.xlsx>
import sys, os, re, json, html, subprocess, time, openpyxl
here = os.path.dirname(os.path.abspath(__file__)); p = os.path.join(here, "barcodes.json")
bc = json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}
ws = openpyxl.load_workbook(sys.argv[1]).worksheets[0]
ids = []
for r in ws.iter_rows(min_row=3, values_only=True):
    try: ids.append(str(int(float(r[0]))))
    except Exception: pass
todo = [i for i in ids if i not in bc]; fail = []
for i in todo:
    h = subprocess.run(["curl", "-s", "-m", "25", "https://www.blackpearl.com.tw/productdetail_tw.php?id=" + i], capture_output=True).stdout.decode("utf8", "replace")
    t = html.unescape(re.sub(r"<[^>]+>", " ", h))
    m = re.search(r"品號\s*[:：]\s*([0-9A-Za-z\-]{4,20})", t)
    if "itemTitle" not in h: fail.append(i)
    else: bc[i] = m.group(1) if m else ""
    time.sleep(0.25)
json.dump(bc, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=0, sort_keys=True)
print("OK 新抓 %d 筆；有條碼 %d／共 %d；頁面抓不到 %s；頁面沒寫品號 %s" % (len(todo) - len(fail), sum(1 for i in ids if bc.get(i)), len(ids), fail, [i for i in ids if bc.get(i) == ""]))
