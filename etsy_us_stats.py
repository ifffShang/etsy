"""
etsy_us_stats.py
────────────────
从 Alura.io 抓取各品类 Etsy 最畅销产品数据，
计算美国地区：总销量、月销量、平均价格、最高价格、
销量最高产品链接，输出到 Excel。

运行方式：
  /Users/yifeishang/etsy_venv/bin/python3 etsy_us_stats.py
"""

import re
import time
import requests
from bs4 import BeautifulSoup
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 请求头 ────────────────────────────────────────────────────────
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

# ── 品类页面 ──────────────────────────────────────────────────────
CATEGORIES = {
    "Home & Living":      "https://www.alura.io/best-selling-etsy-items/home-living",
    "Jewelry":            "https://www.alura.io/best-selling-etsy-items/jewelry",
    "Pet Supplies":       "https://www.alura.io/best-selling-etsy-items/pet-supplies",
    "Weddings":           "https://www.alura.io/best-selling-etsy-items/weddings",
    "Toys & Games":       "https://www.alura.io/best-selling-etsy-items/toys-games",
    "Art & Collectibles": "https://www.alura.io/best-selling-etsy-items/art-collectibles",
    "Accessories":        "https://www.alura.io/best-selling-etsy-items/accessories",
    "Craft Supplies":     "https://www.alura.io/best-selling-etsy-items/craft-supplies-tools",
    "Clothing":           "https://www.alura.io/best-selling-etsy-items/clothing",
    "Bath & Beauty":      "https://www.alura.io/best-selling-etsy-items/bath-beauty",
}

# ── HTML 结构（已逆向）────────────────────────────────────────────
# <a class="bs-table-row listing" href="https://www.etsy.com/listing/...">
#   <div class="bs-table-text-rank">  rank  </div>
#   <div class="bs-shop-wrap">
#     <img alt="产品标题" .../>
#     <div class="bs-table-text">  产品标题  </div>
#   </div>
#   <div class="bs-table-text">  总销量  </div>
#   <div class="bs-table-text">  月销量  </div>
#   <div class="bs-table-item-wrap">
#     <div class="bs-table-text">  USD/GBP/...  </div>
#     <div class="bs-table-text">  估算总收入  </div>
#   </div>
#   <div class="bs-table-text">  品类名  </div>
# </a>

def parse_int(s):
    s = re.sub(r"[^\d]", "", str(s or ""))
    return int(s) if s else None

def fetch_category(name, url):
    print(f"  [{name}] fetching ...", end=" ", flush=True)
    try:
        resp = requests.get(url, headers=HEADERS, timeout=25)
    except Exception as e:
        print(f"ERROR: {e}")
        return []

    if resp.status_code != 200:
        print(f"HTTP {resp.status_code}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    listings = soup.select("a.listing")        # 每个产品行
    products = []

    for tag in listings:
        href = tag.get("href", "")

        # 只保留 Etsy listing URL（过滤模板占位行）
        if "etsy.com/listing/" not in href:
            continue

        # 产品标题：优先用 img alt，再用 div.bs-table-text
        img = tag.select_one("img.listing")
        title = (img.get("alt") or "").strip() if img else ""
        if not title:
            shop_wrap = tag.select_one("div.bs-shop-wrap div.bs-table-text")
            title = shop_wrap.get_text(strip=True) if shop_wrap else ""

        # 所有 bs-table-text div（按出现顺序）
        texts = [d.get_text(strip=True) for d in tag.select("div.bs-table-text")]
        # 排除 shop-wrap 里的标题文本，留下纯数字/货币字段
        # 已知顺序（shop-wrap 之后）: 总销量, 月销量, 货币, 收入, 品类
        # shop-wrap 里有 1 个 div.bs-table-text（标题），滤掉长文本
        nums = [t for t in texts if re.match(r"^\d[\d,]*$", t)]   # 纯数字
        currency_tags = tag.select("div.bs-table-item-wrap div.bs-table-text")
        currency = currency_tags[0].get_text(strip=True) if len(currency_tags) > 0 else ""
        revenue_raw = currency_tags[1].get_text(strip=True) if len(currency_tags) > 1 else ""

        total_sales = parse_int(nums[0]) if len(nums) > 0 else None
        monthly     = parse_int(nums[1]) if len(nums) > 1 else None
        revenue     = parse_int(revenue_raw)

        # 估算单价 = 收入 / 总销量（仅 USD 才计入均价）
        est_price = None
        if revenue and total_sales and total_sales > 0 and currency == "USD":
            est_price = round(revenue / total_sales, 2)

        products.append({
            "category": name,
            "title":    title[:150],
            "sales":    total_sales,
            "monthly":  monthly,
            "currency": currency,
            "revenue":  revenue,
            "est_price": est_price,   # 估算单价（仅 USD 有效）
            "link":     href,
        })

    print(f"{len(products)} listings")
    return products


def main():
    print("=" * 60)
    print("  Etsy US Stats Collector  (source: Alura.io)")
    print("=" * 60)

    all_products = []
    for name, url in CATEGORIES.items():
        rows = fetch_category(name, url)
        all_products.extend(rows)
        time.sleep(1.5)

    # 只保留 USD 产品（美国市场）
    usd_products = [p for p in all_products if p["currency"] == "USD"]
    print(f"\n总抓取: {len(all_products)} 条  |  USD(美国): {len(usd_products)} 条")

    if not usd_products:
        print("⚠️  未获取到 USD 产品数据")
        return

    # ── 按品类汇总 ────────────────────────────────────────────────
    cat_groups = defaultdict(list)
    for p in usd_products:
        cat_groups[p["category"]].append(p)

    summary_rows = []
    for cat, items in cat_groups.items():
        sales_list  = [i["sales"]     for i in items if i["sales"]     is not None]
        mo_list     = [i["monthly"]   for i in items if i["monthly"]   is not None]
        price_list  = [i["est_price"] for i in items if i["est_price"] is not None]
        rev_list    = [i["revenue"]   for i in items if i["revenue"]   is not None]

        top = max(items, key=lambda x: x["sales"] or 0)

        summary_rows.append({
            "category":    cat,
            "count":       len(items),
            "total_sales": sum(sales_list)              if sales_list else None,
            "total_mo":    sum(mo_list)                 if mo_list    else None,
            "avg_price":   round(sum(price_list)/len(price_list), 2) if price_list else None,
            "max_price":   max(price_list)              if price_list else None,
            "total_rev":   sum(rev_list)                if rev_list   else None,
            "top_title":   top["title"],
            "top_sales":   top["sales"],
            "top_mo":      top["monthly"],
            "top_rev":     top["revenue"],
            "top_link":    top["link"],
        })

    # 全局
    all_s  = [r["total_sales"] for r in summary_rows if r["total_sales"]]
    all_mo = [r["total_mo"]    for r in summary_rows if r["total_mo"]]
    all_p  = [p["est_price"]   for p in usd_products if p["est_price"]]
    all_r  = [p["revenue"]     for p in usd_products if p["revenue"]]
    gtop   = max(usd_products, key=lambda x: x["sales"] or 0)

    # ── Excel ─────────────────────────────────────────────────────
    wb = openpyxl.Workbook()
    THIN   = Side(style="thin", color="D0D0D0")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    H_FILL = PatternFill("solid", fgColor="1F3864")
    H_FONT = Font(bold=True, color="FFFFFF", size=11)

    CAT_PAL = ["4472C433","ED7D3133","A9D18E33","FF6B6B33","FFC00033",
               "7030A033","00B0F033","70AD4733","F4B94233","C55A1133"]

    def hdr(ws, vals):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=1, column=c, value=v)
            cell.fill = H_FILL; cell.font = H_FONT; cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30

    def dc(ws, r, c, v, bold=False, link=None, fill=None, num_fmt=None):
        cell = ws.cell(row=r, column=c, value=v)
        cell.font = Font(
            bold=bold, size=10,
            color="0563C1" if link else "000000",
            underline="single" if link else None
        )
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        if link:
            cell.hyperlink = link
        if fill:
            cell.fill = fill
        if num_fmt:
            cell.number_format = num_fmt
        return cell

    # ── Sheet 1: 品类汇总（美国 USD）─────────────────────────────
    ws1 = wb.active
    ws1.title = "品类汇总 (US)"
    h1 = ["品类","产品数(USD)","总销量","月销量合计","估算均价(USD)",
          "估算最高价(USD)","估算总收入(USD)","销量TOP产品","TOP总销量","TOP月销量","TOP产品链接"]
    w1 = [22,13,14,14,16,18,20,55,12,12,52]
    for i, w in enumerate(w1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    hdr(ws1, h1)

    for ri, row in enumerate(summary_rows, 2):
        f = PatternFill("solid", fgColor=CAT_PAL[(ri-2) % len(CAT_PAL)])
        a = PatternFill("solid", fgColor="F5F5F5") if ri%2==0 else None
        dc(ws1, ri, 1,  row["category"],  bold=True, fill=f)
        dc(ws1, ri, 2,  row["count"],     fill=a)
        dc(ws1, ri, 3,  row["total_sales"],fill=a, num_fmt="#,##0")
        dc(ws1, ri, 4,  row["total_mo"],  fill=a, num_fmt="#,##0")
        dc(ws1, ri, 5,  row["avg_price"], fill=a, num_fmt='"$"#,##0.00')
        dc(ws1, ri, 6,  row["max_price"], fill=a, num_fmt='"$"#,##0.00')
        dc(ws1, ri, 7,  row["total_rev"], fill=a, num_fmt='"$"#,##0')
        dc(ws1, ri, 8,  row["top_title"],  fill=a)
        dc(ws1, ri, 9,  row["top_sales"],  fill=a, num_fmt="#,##0")
        dc(ws1, ri, 10, row["top_mo"],     fill=a, num_fmt="#,##0")
        dc(ws1, ri, 11, row["top_link"] or "—",
           link=row["top_link"] if row["top_link"] else None, fill=a)
        ws1.row_dimensions[ri].height = 22

    # 合计行
    tr = len(summary_rows) + 2
    tf = PatternFill("solid", fgColor="1F3864")
    for c in range(1, 12):
        cell = ws1.cell(row=tr, column=c)
        cell.fill = tf; cell.border = BORDER
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(vertical="center")
    ws1.cell(row=tr, column=1).value  = "全局合计 / 最优"
    ws1.cell(row=tr, column=2).value  = len(usd_products)
    ws1.cell(row=tr, column=3).value  = sum(all_s)  if all_s  else None
    ws1.cell(row=tr, column=3).number_format = "#,##0"
    ws1.cell(row=tr, column=4).value  = sum(all_mo) if all_mo else None
    ws1.cell(row=tr, column=4).number_format = "#,##0"
    ws1.cell(row=tr, column=5).value  = round(sum(all_p)/len(all_p), 2) if all_p else None
    ws1.cell(row=tr, column=5).number_format = '"$"#,##0.00'
    ws1.cell(row=tr, column=6).value  = max(all_p)  if all_p  else None
    ws1.cell(row=tr, column=6).number_format = '"$"#,##0.00'
    ws1.cell(row=tr, column=7).value  = sum(all_r)  if all_r  else None
    ws1.cell(row=tr, column=7).number_format = '"$"#,##0'
    ws1.cell(row=tr, column=8).value  = gtop["title"]
    ws1.cell(row=tr, column=9).value  = gtop["sales"]
    ws1.cell(row=tr, column=9).number_format = "#,##0"
    ws1.cell(row=tr, column=10).value = gtop["monthly"]
    ws1.cell(row=tr, column=10).number_format = "#,##0"
    lc = ws1.cell(row=tr, column=11, value=gtop["link"] or "—")
    if gtop["link"]:
        lc.hyperlink = gtop["link"]
        lc.font = Font(bold=True, color="87CEEB", underline="single", size=10)
    ws1.row_dimensions[tr].height = 24
    ws1.freeze_panes = "A2"

    # ── Sheet 2: 产品明细（USD，按销量降序）──────────────────────
    ws2 = wb.create_sheet("产品明细 (US USD)")
    h2 = ["排名","品类","产品标题","总销量","月销量","估算单价(USD)","估算总收入(USD)","Etsy 链接"]
    w2 = [6, 20, 60, 12, 10, 16, 18, 55]
    for i, w in enumerate(w2, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    hdr(ws2, h2)

    sorted_p = sorted(usd_products, key=lambda x: x["sales"] or 0, reverse=True)
    for ri, p in enumerate(sorted_p, 2):
        a = PatternFill("solid", fgColor="F5F5F5") if ri%2==0 else None
        dc(ws2, ri, 1,  ri-1,              fill=a)
        dc(ws2, ri, 2,  p["category"],     fill=a)
        dc(ws2, ri, 3,  p["title"],        fill=a)
        dc(ws2, ri, 4,  p["sales"],        fill=a, num_fmt="#,##0")
        dc(ws2, ri, 5,  p["monthly"],      fill=a, num_fmt="#,##0")
        dc(ws2, ri, 6,  p["est_price"],    fill=a, num_fmt='"$"#,##0.00')
        dc(ws2, ri, 7,  p["revenue"],      fill=a, num_fmt='"$"#,##0')
        dc(ws2, ri, 8,  p["link"] or "—",
           link=p["link"] if p["link"] else None, fill=a)
        ws2.row_dimensions[ri].height = 18
    ws2.freeze_panes = "A2"

    # ── Sheet 3: 数据说明 ─────────────────────────────────────────
    ws3 = wb.create_sheet("数据说明")
    notes = [
        ("抓取来源",   "Alura.io 公开最畅销品类页面"),
        ("地区过滤",   "仅保留 currency=USD 的产品（美国市场）"),
        ("总销量",     "该 listing 历史累计销量（Alura 估算值）"),
        ("月销量",     "近期月均销量（Alura 估算值）"),
        ("估算单价",   "= 估算总收入 ÷ 总销量（非真实挂牌价，仅供参考）"),
        ("估算总收入", "= Alura 给出的 revenue 字段（标价 × 总销量，非实际到手金额）"),
        ("最高价格",   "品类内估算单价最高的 listing"),
        ("TOP产品链接","可直接点击跳转 Etsy listing 页（需网络）"),
        ("数据时间",   "Alura 页面更新于 2026-03-16（页面显示时间）"),
        ("注意",       "Etsy 不公开真实销量，所有数字为 Alura 第三方估算，仅供参考"),
        ("品类覆盖",   "Home & Living / Jewelry / Pet Supplies / Weddings / Toys & Games / "
                       "Art & Collectibles / Accessories / Craft Supplies / Clothing / Bath & Beauty"),
    ]
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 80
    for ri, (k, v) in enumerate(notes, 1):
        ws3.cell(row=ri, column=1, value=k).font = Font(bold=True, size=10)
        ws3.cell(row=ri, column=2, value=v).font = Font(size=10)
        ws3.row_dimensions[ri].height = 18

    out = "/Users/yifeishang/Desktop/etsy_us_stats.xlsx"
    wb.save(out)

    # ── 终端预览 ──────────────────────────────────────────────────
    print("\n── 全局统计（美国 USD）──────────────────────────────────")
    print(f"  总产品数   : {len(usd_products):,}")
    print(f"  总销量合计 : {sum(all_s):,}"  if all_s  else "  总销量合计 : —")
    print(f"  月销量合计 : {sum(all_mo):,}" if all_mo else "  月销量合计 : —")
    print(f"  全局均价   : ${sum(all_p)/len(all_p):.2f}" if all_p else "  全局均价   : —")
    print(f"  最高单价   : ${max(all_p):.2f}"  if all_p else "  最高单价   : —")
    print(f"  总收入合计 : ${sum(all_r):,}"     if all_r else "  总收入合计 : —")
    print(f"  销量TOP产品: {gtop['title'][:65]}")
    print(f"  TOP链接    : {gtop['link']}")
    print(f"\n✅ 已保存：{out}")


if __name__ == "__main__":
    main()
