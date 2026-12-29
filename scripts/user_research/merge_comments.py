from common import HEADERS, ROOT, deduplicate, read_csv, write_xlsx


def main():
    paths = [ROOT / "xiaohongshu_collected.csv", ROOT / "bilibili_collected.csv",
             ROOT / "yiciyuan_forum.csv"]
    rows = []
    for path in paths:
        if path.exists():
            rows.extend(read_csv(path))
        elif path.name == "yiciyuan_forum.csv":
            raise FileNotFoundError(f"找不到论坛模板：{path}")
        else:
            print(f"尚无采集文件：{path.name}")
    unique = list(deduplicate(rows))
    write_xlsx(ROOT / "raw_comments.xlsx", [("原始数据", HEADERS, unique)])
    print(f"已合并 {len(unique)} 条（去除完全重复记录 {len(rows) - len(unique)} 条）。")


if __name__ == "__main__":
    main()
