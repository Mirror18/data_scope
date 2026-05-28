"""
从Fiverr页面抓取：卖家显示名称、是否提供咨询、起步价
数据来源：Excel中的Gig URL
"""

import os, sys, json, time, traceback
import openpyxl
import cloudscraper
from bs4 import BeautifulSoup

INPUT_DIR = "/home/ubuntu/python-script/Digital marketing"
OUTPUT_FILE = os.path.join(INPUT_DIR, "Digital_Marketing_抓取汇总.xlsx")
PROGRESS_FILE = "/tmp/fiverr_progress_v2.json"
DELAY = 5  # 请求间隔秒数
MAX_RETRIES = 3
RETRY_WAIT = 45  # 403后等待秒数


def load_progress():
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r") as f:
            return json.load(f)
    return {"completed_urls": {}, "results": []}


def save_progress(progress):
    with open(PROGRESS_FILE, "w") as f:
        json.dump(progress, f, ensure_ascii=False)


def create_scraper():
    return cloudscraper.create_scraper(
        browser={"browser": "chrome", "platform": "windows", "mobile": False}
    )


def scrape_gig_info(scraper, url):
    """抓取单个Fiverr Gig页面：卖家名、是否提供咨询、起步价"""
    result = {"url": url, "seller": "", "consultation": "", "starting_price": "", "error": None}

    for attempt in range(MAX_RETRIES):
        try:
            resp = scraper.get(url, timeout=30)
            if resp.status_code == 403:
                if attempt < MAX_RETRIES - 1:
                    sys.stdout.write(f"      403,等待重试({attempt+1}/{MAX_RETRIES})...\n")
                    sys.stdout.flush()
                    time.sleep(RETRY_WAIT)
                    scraper = create_scraper()
                    continue
                result["error"] = "HTTP 403"
                return result, scraper

            if resp.status_code != 200:
                result["error"] = f"HTTP {resp.status_code}"
                return result, scraper

            break
        except Exception as e:
            if attempt < MAX_RETRIES - 1:
                time.sleep(RETRY_WAIT)
                scraper = create_scraper()
                continue
            result["error"] = str(e)
            return result, scraper

    try:
        soup = BeautifulSoup(resp.text, "html.parser")

        # 提取卖家名称 - 从页面中找seller信息
        # Fiverr页面中seller name通常在特定位置
        seller_name = ""

        # 方法1: 从script标签中提取JSON数据
        for script in soup.find_all("script"):
            if not script.string:
                continue
            text = script.string
            if '"seller_name"' in text or '"sellerName"' in text or '"username"' in text:
                try:
                    # 尝试找seller_name
                    for key in ['"seller_name"', '"sellerName"', '"username"', '"displayName"']:
                        idx = text.find(key)
                        if idx != -1:
                            # 提取值
                            start = text.find('"', idx + len(key) + 1)
                            if start != -1:
                                end = text.find('"', start + 1)
                                if end != -1:
                                    val = text[start+1:end]
                                    if val and len(val) < 50 and not val.startswith('http'):
                                        seller_name = val
                                        break
                except:
                    pass
            if seller_name:
                break

        # 方法2: 如果方法1没找到，从页面HTML元素中找
        if not seller_name:
            # 找seller链接
            for a in soup.find_all("a", href=lambda x: x and "/seller/" in str(x)):
                name_text = a.get_text(strip=True)
                if name_text and len(name_text) < 50:
                    seller_name = name_text
                    break

        # 方法3: 从profile section找
        if not seller_name:
            # 查找包含seller信息的div
            for el in soup.find_all(attrs={"class": lambda x: x and "seller" in str(x).lower()}):
                text = el.get_text(strip=True)
                if text and len(text) < 50:
                    seller_name = text
                    break

        result["seller"] = seller_name

        # 提取是否提供咨询
        consultation = "否"
        if '"consultation"' in resp.text or '"isConsultation"' in resp.text:
            # 查找consultation数据
            for script in soup.find_all("script"):
                if not script.string:
                    continue
                text = script.string
                if '"consultation"' in text or '"consultationData"' in text:
                    # 查找附近是否有pricing数据（有定价=提供咨询）
                    if '"pricing"' in text and '"ACTIVE"' in text:
                        consultation = "是"
                        break
                    # 查找isEnabled或类似字段
                    idx = text.find('"consultation"')
                    if idx != -1:
                        nearby = text[idx:idx+200]
                        if 'true' in nearby.lower() or 'active' in nearby.lower():
                            consultation = "是"
                            break

        # 也检查页面上的咨询按钮
        if consultation == "否":
            for btn in soup.find_all(string=lambda x: x and "consultation" in str(x).lower()):
                consultation = "是"
                break
            for btn in soup.find_all(string=lambda x: x and "consult" in str(x).lower()):
                if "book" in str(btn).lower() or "request" in str(btn).lower():
                    consultation = "是"
                    break

        result["consultation"] = consultation

        # 提取起步价 - 从LD+JSON或页面中
        starting_price = ""

        # 方法1: 从LD+JSON的AggregateOffer中获取
        for ld_script in soup.find_all("script", type="application/ld+json"):
            try:
                data = json.loads(ld_script.string)
                if data.get("@type") == "Product" and "offers" in data:
                    offers = data["offers"]
                    low_price = offers.get("lowPrice")
                    if low_price:
                        starting_price = f"${low_price}"
                        break
            except:
                pass

        # 方法2: 从packageList中获取最低价
        if not starting_price:
            for script in soup.find_all("script"):
                if not script.string:
                    continue
                text = script.string
                if '"packageList"' in text:
                    try:
                        idx = text.find('"packageList"')
                        arr_start = text.find("[", idx)
                        bracket_count = 0
                        arr_end = arr_start
                        for j in range(arr_start, min(len(text), arr_start + 50000)):
                            if text[j] == "[":
                                bracket_count += 1
                            elif text[j] == "]":
                                bracket_count -= 1
                                if bracket_count == 0:
                                    arr_end = j + 1
                                    break
                        packages = json.loads(text[arr_start:arr_end])
                        if packages:
                            min_price = min(p.get("price", float('inf')) for p in packages)
                            starting_price = f"${min_price/100:.0f}"
                    except:
                        pass
                    break

        result["starting_price"] = starting_price

    except Exception as e:
        result["error"] = str(e)

    return result, scraper


def main():
    files = sorted([
        f for f in os.listdir(INPUT_DIR)
        if f.endswith(".xlsx") and "汇总" not in f and "抓取" not in f
    ])

    sys.stdout.write(f"找到 {len(files)} 个Excel文件\n")
    sys.stdout.flush()

    # 收集所有URL
    all_urls = []  # [(category, url), ...]
    for fname in files:
        filepath = os.path.join(INPUT_DIR, fname)
        category = fname.replace("fiverr_", "").replace(".xlsx", "").replace("_", " ")
        wb = openpyxl.load_workbook(filepath)
        ws = wb.active
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        url_col = headers.index("Gig URL") + 1 if "Gig URL" in headers else None
        if not url_col:
            wb.close()
            continue
        for row in range(2, ws.max_row + 1):
            url = ws.cell(row=row, column=url_col).value
            if url and str(url).startswith("http"):
                all_urls.append((category, str(url)))
        wb.close()

    sys.stdout.write(f"共 {len(all_urls)} 个URL待抓取\n\n")
    sys.stdout.flush()

    # 加载进度
    progress = load_progress()
    completed = progress.get("completed_urls", {})
    results = progress.get("results", [])

    scraper = create_scraper()
    total = len(all_urls)

    for i, (category, url) in enumerate(all_urls, 1):
        if url in completed:
            continue

        sys.stdout.write(f"[{i}/{total}] {category} | {url[:70]}...\n")
        sys.stdout.flush()

        result, scraper = scrape_gig_info(scraper, url)

        row_data = {
            "子分类": category,
            "卖家显示名": result["seller"],
            "是否提供咨询": result["consultation"],
            "起步价(USD)": result["starting_price"],
            "Gig URL": url,
            "抓取状态": result.get("error") or "成功",
        }
        results.append(row_data)
        completed[url] = True

        # 保存进度
        progress["completed_urls"] = completed
        progress["results"] = results
        save_progress(progress)

        # 每10条保存一次Excel
        if i % 10 == 0:
            save_to_excel(results)

        sys.stdout.write(f"  => 卖家: {result['seller']}, 咨询: {result['consultation']}, 起步价: {result['starting_price']}, 状态: {row_data['抓取状态']}\n\n")
        sys.stdout.flush()

        time.sleep(DELAY)

    # 最终保存
    save_to_excel(results)

    # 清理进度
    if os.path.exists(PROGRESS_FILE):
        os.remove(PROGRESS_FILE)

    sys.stdout.write(f"\n全部完成！共 {len(results)} 条记录\n")
    sys.stdout.write(f"输出文件: {OUTPUT_FILE}\n")
    sys.stdout.flush()


def save_to_excel(results):
    out_wb = openpyxl.Workbook()
    ws = out_wb.active
    ws.title = "汇总"

    headers = ["子分类", "卖家显示名", "是否提供咨询", "起步价(USD)", "Gig URL", "抓取状态"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    for i, row_data in enumerate(results, 2):
        ws.cell(row=i, column=1, value=row_data.get("子分类", ""))
        ws.cell(row=i, column=2, value=row_data.get("卖家显示名", ""))
        ws.cell(row=i, column=3, value=row_data.get("是否提供咨询", ""))
        ws.cell(row=i, column=4, value=row_data.get("起步价(USD)", ""))
        ws.cell(row=i, column=5, value=row_data.get("Gig URL", ""))
        ws.cell(row=i, column=6, value=row_data.get("抓取状态", ""))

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


if __name__ == "__main__":
    main()
