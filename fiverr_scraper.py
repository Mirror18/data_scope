"""
Fiverr Gig 数据抓取脚本
从Excel文件中读取Gig URL，抓取标题、About this gig、收费方案
支持断点续传和重试
"""

import os
import sys
import re
import json
import time
import traceback
import openpyxl
import cloudscraper
from bs4 import BeautifulSoup

INPUT_DIR = "/home/ubuntu/python-script/Digital marketing"
PROGRESS_FILE = "/tmp/fiverr_progress.json"
# 请求间隔（秒），避免被封
REQUEST_DELAY = 4
# 403重试次数
MAX_RETRIES = 3
# 403重试等待时间
RETRY_WAIT = 30


def load_progress():
    """加载进度"""
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r") as f:
            return json.load(f)
    return {}


def save_progress(progress):
    """保存进度"""
    with open(PROGRESS_FILE, "w") as f:
        json.dump(progress, f)


def scrape_gig(scraper, url, retries=MAX_RETRIES):
    """抓取单个Fiverr Gig页面，返回标题、About this gig、收费方案"""
    result = {
        "url": url,
        "title": "",
        "about_this_gig": "",
        "packages": [],
        "error": None,
    }

    for attempt in range(retries):
        try:
            resp = scraper.get(url, timeout=30)
            if resp.status_code == 403:
                if attempt < retries - 1:
                    sys.stdout.write(f"    403重试({attempt+1}/{retries})...\n")
                    sys.stdout.flush()
                    time.sleep(RETRY_WAIT)
                    # 重新创建scraper
                    scraper = cloudscraper.create_scraper(
                        browser={"browser": "chrome", "platform": "windows", "mobile": False}
                    )
                    continue
                else:
                    result["error"] = f"HTTP 403 (重试{retries}次后仍被拦截)"
                    return result

            if resp.status_code != 200:
                result["error"] = f"HTTP {resp.status_code}"
                return result

            # 成功获取页面
            break

        except Exception as e:
            if attempt < retries - 1:
                sys.stdout.write(f"    异常重试({attempt+1}/{retries}): {e}\n")
                sys.stdout.flush()
                time.sleep(RETRY_WAIT)
                continue
            result["error"] = str(e)
            return result

    try:
        soup = BeautifulSoup(resp.text, "html.parser")

        # 1. 提取标题
        h1 = soup.find("h1")
        if h1:
            result["title"] = h1.get_text(strip=True)

        # 2. 提取 About this gig
        about_h2 = soup.find("h2", string=lambda x: x and "About this gig" in str(x))
        if about_h2:
            header = about_h2.find_parent("header")
            if header:
                parent_div = header.find_parent("div")
                if parent_div:
                    paragraphs = parent_div.find_all("p")
                    about_texts = [p.get_text(strip=True) for p in paragraphs if p.get_text(strip=True)]
                    result["about_this_gig"] = "\n".join(about_texts)

        # 3. 提取收费方案
        packages = extract_packages_from_html(resp.text)
        result["packages"] = packages

    except Exception as e:
        result["error"] = str(e)

    return result, scraper


def extract_packages_from_html(html_text):
    """从HTML中提取packages JSON数据"""
    soup = BeautifulSoup(html_text, "html.parser")
    scripts = soup.find_all("script")

    for script in scripts:
        if not script.string:
            continue
        text = script.string

        if '"packageList"' not in text:
            continue

        try:
            idx = text.find('"packageList"')
            arr_start = text.find("[", idx)
            if arr_start == -1:
                continue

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

            pkg_json = text[arr_start:arr_end]
            raw_packages = json.loads(pkg_json)

            packages = []
            for pkg in raw_packages:
                pkg_data = {
                    "package_name": pkg.get("title", ""),
                    "description": pkg.get("description", ""),
                    "price_usd": pkg.get("price", 0) / 100,
                    "delivery_days": pkg.get("duration", 0) / 24 if pkg.get("duration") else 0,
                    "revisions": "",
                    "features": [],
                }

                revisions = pkg.get("revisions", {})
                if revisions:
                    val = revisions.get("value", 0)
                    if val == -1 or revisions.get("unlimited"):
                        pkg_data["revisions"] = "Unlimited"
                    else:
                        pkg_data["revisions"] = str(val)

                for feat in pkg.get("features", []):
                    feature_info = {
                        "name": feat.get("label", ""),
                        "included": feat.get("included", False),
                        "value": feat.get("value", ""),
                    }
                    pkg_data["features"].append(feature_info)

                packages.append(pkg_data)

            return packages

        except (json.JSONDecodeError, Exception):
            continue

    return []


def process_excel_file(scraper, filepath, output_dir, file_progress):
    """处理单个Excel文件，抓取所有Gig URL数据并保存"""
    filename = os.path.basename(filepath)
    sys.stdout.write(f"\n{'='*60}\n")
    sys.stdout.write(f"处理文件: {filename}\n")
    sys.stdout.write(f"{'='*60}\n")
    sys.stdout.flush()

    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    url_col = headers.index("Gig URL") + 1 if "Gig URL" in headers else None

    if not url_col:
        sys.stdout.write(f"  未找到Gig URL列，跳过\n")
        sys.stdout.flush()
        wb.close()
        return scraper

    total_rows = ws.max_row - 1
    start_row = file_progress.get("last_row", 1)  # 从上次中断处继续
    sys.stdout.write(f"  共 {total_rows} 个URL待抓取，从第{start_row}个开始\n")
    sys.stdout.flush()

    # 如果有之前的输出文件，加载它；否则创建新的
    output_path = os.path.join(output_dir, filename)
    if start_row > 1 and os.path.exists(output_path):
        out_wb = openpyxl.load_workbook(output_path)
        ws_main = out_wb["Gig详情"]
        ws_pkg = out_wb["收费方案"]
        pkg_row = ws_pkg.max_row + 1
    else:
        out_wb = openpyxl.Workbook()
        ws_main = out_wb.active
        ws_main.title = "Gig详情"

        main_headers = [
            "子分类", "Gig标题(原始)", "Gig类型", "卖家显示名", "卖家等级",
            "卖家国家", "Pro卖家", "Fiverr精选", "提供咨询", "起步价(USD)",
            "起步交付天数", "评价数", "买家评分", "卖家评分", "卖家评价数",
            "套餐数", "支持周期服务", "Gig URL",
            "页面标题", "About this gig", "抓取状态"
        ]
        for col, header in enumerate(main_headers, 1):
            ws_main.cell(row=1, column=col, value=header)

        ws_pkg = out_wb.create_sheet("收费方案")
        pkg_headers = [
            "Gig URL", "方案名称", "方案描述", "价格(USD)",
            "交付天数", "修订次数", "包含特性"
        ]
        for col, header in enumerate(pkg_headers, 1):
            ws_pkg.cell(row=1, column=col, value=header)
        pkg_row = 2

    for row in range(start_row + 1, ws.max_row + 1):
        url = ws.cell(row=row, column=url_col).value
        if not url or not str(url).startswith("http"):
            for col in range(1, ws.max_column + 1):
                ws_main.cell(row=row, column=col, value=ws.cell(row=row, column=col).value)
            ws_main.cell(row=row, column=19, value="")
            ws_main.cell(row=row, column=20, value="")
            ws_main.cell(row=row, column=21, value="URL无效，跳过")
            continue

        sys.stdout.write(f"  [{row-1}/{total_rows}] 抓取: {url[:80]}...\n")
        sys.stdout.flush()

        result = scrape_gig(scraper, url)
        if isinstance(result, tuple):
            gig_data, scraper = result
        else:
            gig_data = result

        # 写入原始数据
        for col in range(1, ws.max_column + 1):
            ws_main.cell(row=row, column=col, value=ws.cell(row=row, column=col).value)

        # 写入新增字段
        ws_main.cell(row=row, column=19, value=gig_data.get("title", ""))
        ws_main.cell(row=row, column=20, value=gig_data.get("about_this_gig", ""))
        status = gig_data.get("error") or "成功"
        if gig_data.get("packages"):
            status += f" ({len(gig_data['packages'])}个方案)"
        ws_main.cell(row=row, column=21, value=status)

        # 写入收费方案
        for pkg in gig_data.get("packages", []):
            ws_pkg.cell(row=pkg_row, column=1, value=url)
            ws_pkg.cell(row=pkg_row, column=2, value=pkg.get("package_name", ""))
            ws_pkg.cell(row=pkg_row, column=3, value=pkg.get("description", ""))
            ws_pkg.cell(row=pkg_row, column=4, value=pkg.get("price_usd", 0))
            ws_pkg.cell(row=pkg_row, column=5, value=pkg.get("delivery_days", 0))
            ws_pkg.cell(row=pkg_row, column=6, value=pkg.get("revisions", ""))

            features_text_parts = []
            for feat in pkg.get("features", []):
                if feat.get("included"):
                    val = feat.get("value")
                    if val and val != 0:
                        features_text_parts.append(f"{feat['name']}: {val}")
                    else:
                        features_text_parts.append(feat["name"])
                else:
                    features_text_parts.append(f"{feat['name']}(不包含)")
            ws_pkg.cell(row=pkg_row, column=7, value="; ".join(features_text_parts))
            pkg_row += 1

        # 每抓取一个URL就保存进度和文件
        try:
            out_wb.save(output_path)
        except Exception as e:
            sys.stdout.write(f"    保存警告: {e}\n")
            sys.stdout.flush()

        # 更新进度
        progress = load_progress()
        progress[filename] = {"last_row": row - 1}
        save_progress(progress)

        # 延迟
        time.sleep(REQUEST_DELAY)

    # 最终保存
    try:
        out_wb.save(output_path)
    except Exception as e:
        sys.stdout.write(f"  最终保存失败: {e}\n")
        sys.stdout.flush()
    wb.close()
    out_wb.close()
    sys.stdout.write(f"  已保存: {output_path}\n")
    sys.stdout.flush()

    return scraper


def main():
    files = [
        f for f in os.listdir(INPUT_DIR)
        if f.endswith(".xlsx") and "汇总" not in f
    ]
    files.sort()

    sys.stdout.write(f"找到 {len(files)} 个Excel文件待处理\n")
    sys.stdout.flush()

    progress = load_progress()

    scraper = cloudscraper.create_scraper(
        browser={"browser": "chrome", "platform": "windows", "mobile": False}
    )

    for i, filename in enumerate(files, 1):
        file_progress = progress.get(filename, {})
        if file_progress.get("completed"):
            sys.stdout.write(f"\n[{i}/{len(files)}] 已完成，跳过: {filename}\n")
            sys.stdout.flush()
            continue

        filepath = os.path.join(INPUT_DIR, filename)
        sys.stdout.write(f"\n[{i}/{len(files)}] 开始处理: {filename}\n")
        sys.stdout.flush()

        try:
            scraper = process_excel_file(scraper, filepath, INPUT_DIR, file_progress)
            # 标记完成
            progress = load_progress()
            progress[filename] = {"completed": True, "last_row": 48}
            save_progress(progress)
        except Exception as e:
            sys.stdout.write(f"  错误: {e}\n")
            sys.stdout.write(traceback.format_exc())
            sys.stdout.flush()
            # 重新创建scraper继续下一个文件
            scraper = cloudscraper.create_scraper(
                browser={"browser": "chrome", "platform": "windows", "mobile": False}
            )

    # 清理进度文件
    if os.path.exists(PROGRESS_FILE):
        os.remove(PROGRESS_FILE)

    sys.stdout.write(f"\n{'='*60}\n")
    sys.stdout.write("全部完成！\n")
    sys.stdout.flush()


if __name__ == "__main__":
    main()
