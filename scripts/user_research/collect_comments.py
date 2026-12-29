import argparse
import re
import sys
from urllib.parse import quote, urljoin, urlsplit

from playwright.sync_api import Error as PlaywrightError, TimeoutError as PlaywrightTimeoutError, sync_playwright

from common import ROOT, deduplicate, parse_likes, read_csv, write_csv

XHS_KEYWORDS = ("易次元 教程", "易次元 代码", "易次元 报错", "易次元 抽卡", "易次元 零基础")
BILI_KEYWORDS = ("易次元 代码教程", "易次元 制作教程")


def text(locator):
    return locator.first.inner_text(timeout=3000).strip() if locator.count() else ""


def safe_goto(page, url, retries=3):
    if retries < 0:
        raise ValueError("retries 不能小于 0")
    page.wait_for_timeout(2000)
    for attempt in range(retries + 1):
        try:
            return page.goto(url, wait_until="domcontentloaded")
        except PlaywrightError as exc:
            if "interrupted by another navigation" not in str(exc) or attempt == retries:
                raise
            page.wait_for_timeout(2500)


def wait_for(page, selector, description):
    try:
        page.locator(selector).first.wait_for(timeout=20000)
    except PlaywrightTimeoutError as exc:
        raise RuntimeError(f"{description}未出现，请检查登录、验证或页面结构：{page.url}") from exc


def scroll(page, count=3):
    for _ in range(count):
        page.mouse.wheel(0, 900)
        page.wait_for_timeout(1200)


def add_rows(platform, rows):
    path = ROOT / f"{platform}_collected.csv"
    existing = list(read_csv(path)) if path.exists() else []
    merged = list(deduplicate(existing + rows))
    write_csv(path, merged)
    print(f"{path.name}：新增 {len(merged) - len(existing)} 条，累计 {len(merged)} 条。")


def bilibili_api(context, url, params, referer):
    response = context.request.get(url, params=params, headers={"Referer": referer})
    try:
        if not response.ok:
            raise RuntimeError(f"B站接口请求失败：HTTP {response.status}，{referer}")
        try:
            result = response.json()
        except ValueError as exc:
            raise RuntimeError(f"B站接口返回的不是有效 JSON：{referer}") from exc
        if not isinstance(result, dict) or type(result.get("code")) is not int:
            raise RuntimeError(f"B站接口响应格式无效：{referer}")
        if result["code"] != 0:
            raise RuntimeError(f"B站接口返回错误 {result['code']}：{result.get('message', '')}，{referer}")
        if not isinstance(result.get("data"), dict):
            raise RuntimeError(f"B站接口缺少数据：{referer}")
        return result["data"]
    finally:
        response.dispose()


def xhs(page, count):
    for keyword in XHS_KEYWORDS:
        safe_goto(page, "https://www.xiaohongshu.com/search_result?keyword=" + quote(keyword))
        wait_for(page, ".note-item a.cover", f"小红书搜索结果（{keyword}）")
        links = page.locator(".note-item a.cover").evaluate_all(
            "(nodes) => nodes.map(n => n.href).filter(Boolean)")
        links = list(dict.fromkeys(links))[:count]
        for link in links:
            safe_goto(page, link)
            wait_for(page, "#detail-title, #detail-desc, .note-content", "小红书笔记")
            page.wait_for_timeout(2500)
            match = re.search(r"/(?:explore|search_result)/([a-zA-Z0-9]+)", urlsplit(link).path)
            if not match:
                raise ValueError(f"无法识别小红书笔记链接：{link}")
            source = f"https://www.xiaohongshu.com/explore/{match.group(1)}"
            title = text(page.locator("#detail-title, .note-content .title"))
            desc = text(page.locator("#detail-desc, .note-content .desc"))
            note = "\n".join(part for part in (title, desc) if part)
            if not note:
                raise RuntimeError(f"无法读取笔记正文：{source}")
            likes = parse_likes(text(page.locator(".interact-container .like-wrapper .count")))
            rows = [("小红书", likes, note, source)]
            if page.locator(".comments-container").count():
                page.locator(".comments-container").first.hover(timeout=5000)
            scroll(page)
            comments = page.locator(".comments-container .comment-item")
            for i in range(comments.count()):
                item = comments.nth(i)
                content = text(item.locator(".content .note-text"))
                if content:
                    likes_text = text(item.locator(".like .count, .like-wrapper .count"))
                    rows.append(("小红书", parse_likes(likes_text), content, source))
            if len(rows) == 1:
                print(f"警告：未读取到评论，请确认页面评论区可见：{source}", file=sys.stderr)
            if any(not row[1] for row in rows):
                print(f"警告：部分小红书点赞数未读到，请核对：{source}", file=sys.stderr)
            add_rows("xiaohongshu", rows)
            page.wait_for_timeout(1500)


def bilibili(page, count):
    for keyword in BILI_KEYWORDS:
        url = ("https://search.bilibili.com/all?keyword=" + quote(keyword)
               + "&order=click")
        safe_goto(page, url)
        wait_for(page, ".bili-video-card", f"B站搜索结果（{keyword}）")
        cards = page.locator(".bili-video-card")
        links = cards.locator('a[href*="/video/BV"]').evaluate_all(
            "(nodes) => nodes.map(n => n.href).filter(Boolean)")
        by_id = {}
        for link in links:
            match = re.search(r"/video/(BV[A-Za-z0-9]+)", link, re.I)
            if match:
                by_id.setdefault(match.group(1), urljoin("https://www.bilibili.com", match.group(0)))
        links = list(by_id.items())[:count]
        if not links:
            raise RuntimeError(f"未找到B站视频：{keyword}")
        if len(links) < count:
            print(f"警告：{keyword} 仅找到 {len(links)} 个视频。", file=sys.stderr)
        for bvid, link in links:
            video = bilibili_api(page.context, "https://api.bilibili.com/x/web-interface/view",
                                 {"bvid": bvid}, link)
            aid = video.get("aid")
            if type(aid) is not int or aid <= 0:
                raise RuntimeError(f"B站视频接口未返回有效 aid：{link}")
            data = bilibili_api(page.context, "https://api.bilibili.com/x/v2/reply/main",
                                {"type": 1, "oid": aid, "mode": 3, "ps": 20}, link)
            if "replies" not in data or (data["replies"] is not None and not isinstance(data["replies"], list)):
                raise RuntimeError(f"B站评论接口返回格式无效：{link}")
            comments = data["replies"] or []
            rows = []
            for item in comments[:20]:
                if (not isinstance(item, dict) or not isinstance(item.get("content"), dict)
                        or not isinstance(item["content"].get("message"), str)
                        or type(item.get("like")) is not int or item["like"] < 0):
                    raise RuntimeError(f"B站评论内容或点赞数格式无效：{link}")
                content = item["content"]["message"].strip()
                if content:
                    rows.append(("B站", str(item["like"]), content, link))
                else:
                    print(f"警告：跳过无文字内容的B站评论：{link}", file=sys.stderr)
            if not rows:
                print(f"警告：B站接口未返回可用的文字评论：{link}", file=sys.stderr)
                continue
            add_rows("bilibili", rows)
            page.wait_for_timeout(1500)


def main():
    parser = argparse.ArgumentParser(description="在可见浏览器中使用个人登录态采集公开内容")
    parser.add_argument("platform", choices=("xiaohongshu", "bilibili"))
    parser.add_argument("--count", type=int, default=6, help="每个关键词采集的笔记或视频数（默认 6）")
    args = parser.parse_args()
    if args.count < 1:
        parser.error("--count 必须大于 0")
    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(ROOT / "browser_profile"), headless=False)
        try:
            page = context.pages[0] if context.pages else context.new_page()
            page.goto("https://www.xiaohongshu.com" if args.platform == "xiaohongshu"
                      else "https://www.bilibili.com", wait_until="domcontentloaded")
            input("请在浏览器中完成登录及必要的人工验证，然后回到终端按 Enter 继续...")
            (xhs if args.platform == "xiaohongshu" else bilibili)(page, args.count)
        finally:
            context.close()


if __name__ == "__main__":
    main()
