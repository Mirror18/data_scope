"""
从Fiverr分类页面HTML中提取：卖家显示名、是否提供咨询、起步价
"""

import os, sys, re, json
import openpyxl
from bs4 import BeautifulSoup

INPUT_DIR = "/home/ubuntu/python-script/Digital marketing"
OUTPUT_FILE = os.path.join(INPUT_DIR, "Digital_Marketing_抓取汇总.xlsx")


def extract_gigs_from_html(filepath):
    """从单个HTML文件中提取gig列表数据"""
    with open(filepath, "r", encoding="utf-8") as f:
        html = f.read()

    soup = BeautifulSoup(html, "html.parser")
    category_name = os.path.basename(filepath).replace(" _ Fiverr.html", "").replace(" Fiverr.html", "").strip()

    for script in soup.find_all("script"):
        if not script.string:
            continue
        text = script.string
        if '"gig_id"' not in text:
            continue

        # 用gig_id分割，每个gig一个数据块
        # 但price在gig_id前面，所以需要用不同的方式提取
        # 策略：找到所有gig_id位置，然后提取每个gig_id前后的完整数据块

        gigs = []
        gig_positions = [m.start() for m in re.finditer(r'"gig_id":(\d+)', text)]

        for i, pos in enumerate(gig_positions):
            # 每个gig的数据从上一个gig_id结束到当前gig_id结束
            if i == 0:
                start = max(0, pos - 3000)
            else:
                start = gig_positions[i - 1]
            end = pos + 2000
            chunk = text[start:end]

            gig = {"category": category_name}

            # 提取gig_id
            gig_id_m = re.search(r'"gig_id":(\d+)', chunk[pos - start:])
            if gig_id_m:
                gig["gig_id"] = gig_id_m.group(1)

            # 提取seller_display_name（优先使用显示名）
            sdn_m = re.search(r'"seller_display_name":"([^"]+)"', chunk)
            if sdn_m:
                gig["seller_display_name"] = sdn_m.group(1)
            else:
                # fallback到seller_name（用户名）
                sn_m = re.search(r'"seller_name":"([^"]+)"', chunk)
                if sn_m:
                    gig["seller_display_name"] = sn_m.group(1)

            # 提取offer_consultation
            consult_m = re.search(r'"offer_consultation":(true|false)', chunk)
            if consult_m:
                gig["consultation"] = "是" if consult_m.group(1) == "true" else "否"
            else:
                gig["consultation"] = "否"

            # 提取起步价 - price字段在gig_id前面
            # 找chunk中最后一个"price"（在gig_id之前）
            price_m = re.search(r'"price":(\d+),"duration":(\d+)', chunk)
            if price_m:
                gig["starting_price"] = int(price_m.group(1))
                gig["delivery_days"] = int(price_m.group(2))
            else:
                # 尝试其他价格模式
                price_m2 = re.search(r'"price":(\d+)', chunk)
                if price_m2:
                    gig["starting_price"] = int(price_m2.group(1))
                else:
                    gig["starting_price"] = None

            # 提取title
            title_m = re.search(r'"title":"([^"]{5,300})"', chunk)
            if title_m:
                gig["title"] = title_m.group(1)

            # 提取is_pro
            pro_m = re.search(r'"is_pro":(true|false)', chunk)
            if pro_m:
                gig["is_pro"] = pro_m.group(1) == "true"

            # 提取seller_name（用于URL）
            sn_m = re.search(r'"seller_name":"([^"]+)"', chunk)
            slug_m = re.search(r'"cached_slug":"([^"]+)"', chunk)
            if sn_m and slug_m:
                gig["url"] = f"https://www.fiverr.com/{sn_m.group(1)}/{slug_m.group(1)}"

            if "seller_display_name" in gig:
                gigs.append(gig)

        # 去重 - 按gig_id
        seen = set()
        unique_gigs = []
        for g in gigs:
            gid = g.get("gig_id", "")
            if gid and gid not in seen:
                seen.add(gid)
                unique_gigs.append(g)

        return category_name, unique_gigs

    return category_name, []


def main():
    html_files = sorted([
        f for f in os.listdir(INPUT_DIR)
        if f.endswith(".html")
    ])

    sys.stdout.write(f"找到 {len(html_files)} 个HTML文件\n\n")
    sys.stdout.flush()

    all_gigs = []

    for i, fname in enumerate(html_files, 1):
        filepath = os.path.join(INPUT_DIR, fname)
        category, gigs = extract_gigs_from_html(filepath)
        sys.stdout.write(f"[{i}/{len(html_files)}] {category}: {len(gigs)} 个gig\n")
        sys.stdout.flush()
        all_gigs.extend(gigs)

    sys.stdout.write(f"\n共 {len(all_gigs)} 条记录\n")
    sys.stdout.flush()

    # 保存到Excel
    out_wb = openpyxl.Workbook()
    ws = out_wb.active
    ws.title = "汇总"

    headers = [
        "子分类", "卖家显示名", "是否提供咨询", "起步价(USD)",
        "交付天数", "Pro卖家", "Gig标题", "Gig URL"
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    for i, g in enumerate(all_gigs, 2):
        ws.cell(row=i, column=1, value=g.get("category", ""))
        ws.cell(row=i, column=2, value=g.get("seller_display_name", ""))
        ws.cell(row=i, column=3, value=g.get("consultation", "否"))
        price = g.get("starting_price")
        ws.cell(row=i, column=4, value=price if price is not None else "")
        ws.cell(row=i, column=5, value=g.get("delivery_days", ""))
        ws.cell(row=i, column=6, value="是" if g.get("is_pro") else "否")
        ws.cell(row=i, column=7, value=g.get("title", ""))
        ws.cell(row=i, column=8, value=g.get("url", ""))

    # 列宽
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, min(len(str(cell.value)), 50))
            except:
                pass
        ws.column_dimensions[col_letter].width = max(max_len + 2, 12)

    out_wb.save(OUTPUT_FILE)
    out_wb.close()

    sys.stdout.write(f"\n已保存: {OUTPUT_FILE}\n")
    sys.stdout.flush()


if __name__ == "__main__":
    main()
