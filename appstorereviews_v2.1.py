"""
App Store Reviews Crawler + Rating Summary
App Store 评论采集 + 评分汇总脚本
"""

import os
import re
import json
import ssl
import time
import asyncio
import urllib.request
from datetime import datetime, timedelta

import aiohttp
import xlsxwriter


# ============================================================
# 内置配置
# ============================================================

COUNTRY_INFO = {
    "美国":   {"en_name": "us", "store_front": "143441-1,29",   "language": "en-US"},
    "台湾":   {"en_name": "tw", "store_front": "143470,29",     "language": "zh-Hant-TW"},
    "香港":   {"en_name": "hk", "store_front": "143463,29",     "language": "zh-Hant-HK"},
    "泰国":   {"en_name": "th", "store_front": "143475-2,29",   "language": "th-TH"},
    "日本":   {"en_name": "jp", "store_front": "143462-9,29",   "language": "ja-JP"},
    "韩国":   {"en_name": "kr", "store_front": "143466-13,29",  "language": "ko-KR"},
    "法国":   {"en_name": "fr", "store_front": "143442-3,29",   "language": "fr-FR"},
    "德国":   {"en_name": "de", "store_front": "143443-4,29",   "language": "de-DE"},
    "西班牙":  {"en_name": "es", "store_front": "143454-8,29",   "language": "es-ES"},
    "俄罗斯":  {"en_name": "ru", "store_front": "143469-16,29",  "language": "ru-RU"},
    "乌克兰":  {"en_name": "ua", "store_front": "143492-2,29",   "language": "uk-UA"},
}

# ============================================================
# 工具函数
# ============================================================

def utc_to_utc8(date_str: str) -> str:
    """UTC时间转UTC+8北京时间"""
    try:
        utc_dt = datetime.strptime(date_str, "%Y-%m-%dT%H:%M:%SZ") + timedelta(hours=8)
        return utc_dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return date_str


def sanitize_filename(filename: str) -> str:
    """清理文件名中的非法字符"""
    return re.sub(r'[\\/:*?"<>|]', '_', filename)


# ============================================================
# 核心爬虫
# ============================================================

class AppStoreSpider:
    """App Store 评论采集器 + 评分汇总"""

    REVIEW_API = "https://itunes.apple.com/WebObjects/MZStore.woa/wa/userReviewsRow"
    LOOKUP_API = "https://itunes.apple.com/lookup"

    def __init__(self, batch_size=2, data_quantity=100, sort=4):
        self.batch_size = batch_size
        self.data_quantity = data_quantity
        self.sort = sort
        self.is_running = False

    # ---------- HTTP 请求 ----------

    def _http_get(self, url, headers=None, params=None, verify_ssl=True):
        """同步HTTP GET请求"""
        if params:
            query = "&".join(f"{k}={v}" for k, v in params.items())
            url = f"{url}?{query}"

        req = urllib.request.Request(url, headers=headers or {}, method="GET")

        ctx = None
        if not verify_ssl:
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE

        try:
            with urllib.request.urlopen(req, context=ctx) as resp:
                if resp.status == 200:
                    return {"status": 200, "data": resp.read().decode("utf-8")}
                elif resp.status == 404:
                    return {"status": 404, "message": "Not Found"}
                else:
                    return {"status": resp.status, "message": f"HTTP {resp.status}"}
        except Exception as e:
            return {"status": -1, "message": str(e)}

    async def _async_http_get(self, url, headers=None, params=None, verify_ssl=False):
        """异步HTTP GET请求（aiohttp）"""
        try:
            ssl_ctx = False if not verify_ssl else None
            async with aiohttp.ClientSession() as session:
                async with session.get(
                    url, headers=headers, params=params, ssl=ssl_ctx
                ) as resp:
                    text = await resp.text()
                    if resp.status == 200:
                        return {"status": 200, "data": text}
                    elif resp.status == 404:
                        return {"status": 404, "message": "Not Found", "data": text[:200]}
                    else:
                        return {"status": resp.status, "message": f"HTTP {resp.status}", "data": text[:200]}
        except Exception as e:
            return {"status": -1, "message": str(e)}

    # ---------- 请求头组装 ----------

    def _build_review_headers(self, country):
        """组装评论API请求头（伪装iPhone设备）"""
        country_info = COUNTRY_INFO.get(country, {})
        return {
            "Host": "itunes.apple.com",
            "X-Apple-I-MD": "AAAABQAAABBek40mViXauc1Crj0b8MPHAAAAAw==",
            "X-Dsid": "1864864063",
            "X-Apple-I-MD-M": "/NLDbBbhCWzrxwIxN7YXRqt/z0SqmdHDK++ZwKeRi9e7VLLDjc24uWVC9jgJW8gc/asmksPFI0rr+r+J",
            "User-Agent": "AppStore/2.0 iOS/10.3.4 model/iPhone5,2 hwp/s5l8950x build/14G61 (6; dt:82)",
            "Accept": "*/*",
            "X-Apple-Connection-Type": "WiFi",
            "X-Apple-Store-Front": country_info.get("store_front", ""),
            "Accept-Language": country_info.get("language", "en-GB"),
            "X-Apple-I-MD-RINFO": "50660608",
            "origin": "0",
            "X-Apple-Tz": "28800",
        }

    def _build_review_params(self, app_id, start=0, end=500):
        """组装评论API请求参数"""
        return {
            "id": app_id,
            "displayable-kind": "11",
            "startIndex": str(start),
            "endIndex": str(end),
            "sort": str(self.sort),
        }

    # ---------- 获取应用信息 ----------

    def get_app_info(self, country, app_id):
        """从App Store页面获取应用名称"""
        country_info = COUNTRY_INFO.get(country, {})
        en_name = country_info.get("en_name", "")
        if not en_name:
            print(f"  [{country}] 错误: 缺少 en_name 配置")
            return "未知应用"

        url = f"https://apps.apple.com/{en_name}/app/id{app_id}"
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept": "*/*",
        }

        res = self._http_get(url, headers=headers, verify_ssl=False)

        if res.get("status") == 200:
            html = res.get("data", "")
            match = re.search(
                r'<meta\s+name=["\']?apple:title["\']?\s+content=["\']([^"\']+)["\']',
                html, re.I
            )
            if match:
                full_title = match.group(1)
                app_name = re.sub(r'\s+(App\s+)?-\s+App\s+Store$', '', full_title)
                print(f"  [{country}] 应用信息: {app_name}")
                return app_name

        print(f"  [{country}] 应用信息获取失败 ({res.get('status')}: {res.get('message', 'unknown')})，使用默认名称")
        return "未知应用"

    # ---------- 【新增】获取评分汇总 ----------

    def get_rating_summary(self, app_id, REGIONS=None):
        """
        通过 iTunes Search API 获取各国评分汇总数据

        Args:
            app_id: 应用ID
            REGIONS: 地区列表，如 ["美国", "日本"]

        Returns:
            list[dict]: 各国评分汇总
        """
        if REGIONS is None:
            REGIONS = ["美国"]

        summary_list = []
        print(f"[INFO] 开始获取评分汇总 AppID={app_id}")

        for country in REGIONS:
            if country not in COUNTRY_INFO:
                print(f"[WARN] 未知地区: {country}，跳过")
                continue

            en_name = COUNTRY_INFO[country]["en_name"]
            url = f"{self.LOOKUP_API}?id={app_id}&country={en_name}"
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                "Accept": "application/json",
            }

            print(f"  [{country}] 查询评分数据...")
            res = self._http_get(url, headers=headers, verify_ssl=False)

            if res.get("status") != 200:
                print(f"  [{country}] 请求失败: {res.get('message', 'unknown')}")
                continue

            try:
                data = json.loads(res.get("data", "{}"))
            except json.JSONDecodeError:
                print(f"  [{country}] JSON解析失败")
                continue

            results = data.get("results", [])
            if not results:
                print(f"  [{country}] 未找到应用数据")
                continue

            app_data = results[0]
            summary = {
                "appid": str(app_id),
                "app_name": app_data.get("trackName", "未知应用"),
                "country": country,
                "average_user_rating": app_data.get("averageUserRating", "N/A"),
                "user_rating_count": app_data.get("userRatingCount", "N/A"),
                "average_user_rating_current": app_data.get("averageUserRatingForCurrentVersion", "N/A"),
                "user_rating_count_current": app_data.get("userRatingCountForCurrentVersion", "N/A"),
            }
            summary_list.append(summary)
            print(f"  [{country}] 评分: {summary['average_user_rating']}星 ({summary['user_rating_count']}人)")

        print(f"[INFO] 评分汇总完成，共 {len(summary_list)} 个地区")
        return summary_list

    # ---------- 获取评论 ----------

    async def get_app_review(self, app_id, country, app_name):
        """分页获取应用评论，返回评论列表"""
        print(f"  [{country}] 开始获取评论 (目标{self.data_quantity}条)...")

        all_reviews = []
        seen_ids = set()
        page_size = 500

        for start in range(0, self.data_quantity, page_size):
            if not self.is_running:
                print(f"  [{country}] 采集已停止")
                break

            end = min(start + page_size, self.data_quantity)
            params = self._build_review_params(app_id, start, end)
            headers = self._build_review_headers(country)

            print(f"  [{country}] 获取第 {start+1}-{end} 条...")

            res = await self._async_http_get(
                self.REVIEW_API, headers=headers, params=params, verify_ssl=False
            )

            if res.get("status") == 200:
                try:
                    data = json.loads(res.get("data", "{}"))
                except json.JSONDecodeError:
                    print(f"  [{country}] JSON解析失败，原始数据: {res.get('data', '')[:200]}")
                    break

                review_list = data.get("userReviewList", [])

                if not review_list:
                    print(f"  [{country}] 暂无更多评论，停止翻页")
                    break

                for item in review_list:
                    raw_id = item.get("userReviewId", "")
                    if isinstance(raw_id, dict):
                        rid = raw_id
                        review_id = str(rid.get("userReviewId", ""))
                    else:
                        rid = item
                        review_id = str(raw_id)

                    if review_id in seen_ids:
                        continue
                    seen_ids.add(review_id)

                    all_reviews.append({
                        "review_id": review_id,
                        "appid": app_id,
                        "app_name": app_name,
                        "date": utc_to_utc8(rid["date"]) if rid.get("date") else "",
                        "country": country,
                        "name": str(rid.get("name", "")),
                        "rating": str(rid.get("rating", "")),
                        "title": rid.get("title", ""),
                        "body": rid.get("body", ""),
                        "developer_response": rid.get("developerResponse", None),
                    })

            elif res.get("status") == 404:
                print(f"  [{country}] 暂无评论 (404)")
                break
            else:
                print(f"  [{country}] 请求失败: {res.get('message', 'unknown')}")
                if res.get("data"):
                    print(f"  [{country}] 返回内容: {res.get('data')[:300]}")

            await asyncio.sleep(2)

        print(f"  [{country}] 采集完成，共 {len(all_reviews)} 条")
        return all_reviews

    # ---------- 单个任务 ----------

    async def _process_task(self, task, semaphore, results):
        """处理单个采集任务（带并发控制）"""
        async with semaphore:
            app_id = task["app_id"]
            country = task["country"]

            app_name = self.get_app_info(country, app_id)
            reviews = await self.get_app_review(app_id, country, app_name)
            results.extend(reviews)

    # ---------- 主入口 ----------

    def run(self, app_id, REGIONS=None, data_quantity=None, sort=None, batch_size=None):
        """
        运行评论采集

        Args:
            app_id: 应用ID
            REGIONS: 地区列表，如 ["中国", "美国"]
            data_quantity: 每个地区采集条数
            sort: 1=最有帮助 2=最高评价 3=最低评价 4=最新发表
            batch_size: 并发数

        Returns:
            list[dict]: 所有评论列表
        """
        if REGIONS is None:
            REGIONS = ["美国"]
        if data_quantity is not None:
            self.data_quantity = data_quantity
        if sort is not None:
            self.sort = sort
        if batch_size is not None:
            self.batch_size = batch_size

        self.is_running = True

        task_list = []
        for country in REGIONS:
            if country not in COUNTRY_INFO:
                print(f"[WARN] 未知地区: {country}，跳过")
                continue
            task_list.append({"app_id": str(app_id), "country": country})

        if not task_list:
            print("[ERROR] 没有有效的采集任务")
            return []

        print(f"[INFO] 开始采集 AppID={app_id}")
        print(f"       地区={REGIONS}")
        print(f"       每国={self.data_quantity}条 | 排序={self.sort} | 并发={self.batch_size}")

        all_results = []

        async def _run():
            semaphore = asyncio.Semaphore(self.batch_size)
            tasks = [
                self._process_task(task, semaphore, all_results)
                for task in task_list
            ]
            await asyncio.gather(*tasks)

        asyncio.run(_run())

        self.is_running = False
        print(f"[INFO] 全部采集完成，共 {len(all_results)} 条评论")
        return all_results


# ============================================================
# Excel 导出（增强版：支持评分汇总 Sheet）
# ============================================================

def export_to_excel(app_name, review_list, summary_list=None, save_path="./output"):
    """
    导出评论到Excel（按地区分Sheet）
    【新增】如果传入 summary_list，会额外生成"评分汇总" Sheet
    """
    os.makedirs(save_path, exist_ok=True)

    safe_name = sanitize_filename(app_name)
    timestamp = str(int(time.time()))
    file_path = os.path.join(save_path, f"AppStore-{safe_name}_多地区评论_{timestamp}.xlsx")

    workbook = xlsxwriter.Workbook(file_path)

    # ---------- 评分汇总 Sheet ----------
    if summary_list:
        ws_summary = workbook.add_worksheet("评分汇总")
        summary_headers = (
            "APP ID", "应用名称", "地区",
            "平均评分(全版本)", "评分人数(全版本)",
            "平均评分(当前版本)", "评分人数(当前版本)"
        )
        for col, h in enumerate(summary_headers):
            ws_summary.write(0, col, h)

        for row_idx, s in enumerate(summary_list, start=1):
            ws_summary.write(row_idx, 0, s.get("appid", ""))
            ws_summary.write(row_idx, 1, s.get("app_name", ""))
            ws_summary.write(row_idx, 2, s.get("country", ""))
            ws_summary.write(row_idx, 3, s.get("average_user_rating", ""))
            ws_summary.write(row_idx, 4, s.get("user_rating_count", ""))
            ws_summary.write(row_idx, 5, s.get("average_user_rating_current", ""))
            ws_summary.write(row_idx, 6, s.get("user_rating_count_current", ""))

    # ---------- 全部评论 Sheet ----------
    review_headers = ("APP ID", "应用名称", "地区", "发表时间", "作者", "评级", "标题", "内容", "开发者回复")
    ws_all = workbook.add_worksheet("全部评论")
    for col, h in enumerate(review_headers):
        ws_all.write(0, col, h)

    seen = set()
    REGIONS = []
    for r in review_list:
        c = r.get("country", "").strip().lower()
        if c not in seen:
            seen.add(c)
            REGIONS.append(r.get("country", ""))

    country_sheets = {}
    country_rows = {}
    for country in REGIONS:
        ws = workbook.add_worksheet(sanitize_filename(country))
        for col, h in enumerate(review_headers):
            ws.write(0, col, h)
        country_sheets[country] = ws
        country_rows[country] = 1

    row_idx = 1
    for r in review_list:
        values = (
            r.get("appid", ""),
            r.get("app_name", ""),
            r.get("country", ""),
            r.get("date", ""),
            r.get("name", ""),
            str(r.get("rating", "")),
            r.get("title", ""),
            r.get("body", ""),
            r.get("developer_response", ""),
        )

        for col, v in enumerate(values):
            ws_all.write(row_idx, col, v)
        row_idx += 1

        country = r.get("country", "")
        if country in country_sheets:
            c_row = country_rows[country]
            for col, v in enumerate(values):
                country_sheets[country].write(c_row, col, v)
            country_rows[country] = c_row + 1

    workbook.close()
    print(f"[INFO] Excel已导出: {file_path}")
    return file_path


# ============================================================
# 主程序入口
# ============================================================

if __name__ == "__main__":
    # ========== 配置区 ==========
    REGIONS = ["泰国", "美国", "日本", "韩国", "法国", "香港", "台湾"]    # 采集区域

    # AppID 配置
    DEFAULT_APP_ID = "6741892043"   # 其他地区
    TAIWAN_APP_ID = "6749132733"    # 台湾专用

    DATA_QUANTITY = 100                                             # 每采集条数
    SORT = 4                                                        # 排序: 1=最有帮助 2=最高评价 3=最低评价 4=最新发表
    BATCH_SIZE = 2                                                  # 并发数
    EXPORT_PATH = "./output"                                        # Excel导出目录
    # ============================

    # 分离台湾和其他地区
    taiwan_regions = [r for r in REGIONS if r == "台湾"]
    other_regions = [r for r in REGIONS if r != "台湾"]

    spider = AppStoreSpider(batch_size=BATCH_SIZE, data_quantity=DATA_QUANTITY, sort=SORT)

    # ---- 第1步：获取评分汇总（分两组调用）----
    print("\n" + "="*60)
    print("【阶段一】获取各国评分汇总")
    print("="*60)

    rating_summary = []
    if taiwan_regions:
        print(f"[INFO] 台湾区使用 AppID: {TAIWAN_APP_ID}")
        rating_summary.extend(spider.get_rating_summary(app_id=TAIWAN_APP_ID, REGIONS=taiwan_regions))
    if other_regions:
        print(f"[INFO] 其他地区使用 AppID: {DEFAULT_APP_ID}")
        rating_summary.extend(spider.get_rating_summary(app_id=DEFAULT_APP_ID, REGIONS=other_regions))

    # ---- 第2步：采集评论明细（分两组调用）----
    print("\n" + "="*60)
    print("【阶段二】采集评论明细")
    print("="*60)

    reviews = []
    if taiwan_regions:
        print(f"[INFO] 台湾区使用 AppID: {TAIWAN_APP_ID}")
        reviews.extend(spider.run(app_id=TAIWAN_APP_ID, REGIONS=taiwan_regions))
    if other_regions:
        print(f"[INFO] 其他地区使用 AppID: {DEFAULT_APP_ID}")
        reviews.extend(spider.run(app_id=DEFAULT_APP_ID, REGIONS=other_regions))

    # ---- 第3步：统一导出 ----
    print("\n" + "="*60)
    print("【阶段三】导出Excel")
    print("="*60)

    if reviews:
        app_name = reviews[0].get("app_name", "Unknown")
        export_to_excel(app_name, reviews, summary_list=rating_summary, save_path=EXPORT_PATH)
    elif rating_summary:
        app_name = rating_summary[0].get("app_name", "Unknown")
        export_to_excel(app_name, [], summary_list=rating_summary, save_path=EXPORT_PATH)
    else:
        print("[INFO] 无数据，跳过导出")