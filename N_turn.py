import re
import pandas as pd


def _clean_excel_text(text: str) -> str:
    """移除 Excel 不支持的控制字符，避免写入报错。"""
    if not isinstance(text, str):
        return text
    return re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)


def _read_text(txt_path: str) -> str:
    """读取文本，优先 UTF-8，失败回退 GBK。"""
    try:
        with open(txt_path, "r", encoding="utf-8") as f:
            return f.read()
    except UnicodeDecodeError:
        with open(txt_path, "r", encoding="gbk") as f:
            return f.read()


def _extract_block(entry: str, key: str, next_keys: list[str]) -> str:
    """
    提取多行字段：
    key: 当前字段名（如 summarydata）
    next_keys: 后续可能出现的字段名，用于确定结束位置
    """
    next_pattern = "|".join([re.escape(k) for k in next_keys])
    pattern = rf"{re.escape(key)}\s*[:：]\s*(.*?)(?=\n(?:{next_pattern})\s*[:：]|$)"
    match = re.search(pattern, entry, flags=re.DOTALL | re.IGNORECASE)
    return match.group(1).strip() if match else ""


def txt_to_excel(txt_path: str, excel_path: str = "results_N.xlsx") -> None:
    content = _read_text(txt_path)

    # 按分隔线拆分条目（5 个及以上横杠）
    entries = re.split(r"-{5,}", content)
    data_list = []

    for entry in entries:
        entry = entry.strip().strip('"')
        if not entry:
            continue

        query_match = re.search(r"query\s*\[?\d*\]?\s*[:：]\s*(.*?)(?:\n|$)", entry, re.IGNORECASE)
        time_match = re.search(r"time\s*[:：]\s*(.*?)(?:\n|$)", entry, re.IGNORECASE)
        correct_match = re.search(r"是否正确\s*[:：]\s*(.*?)(?:\n|$)", entry, re.IGNORECASE)

        summarydata = _extract_block(entry, "summarydata", ["formatdata"])
        formatdata = _extract_block(entry, "formatdata", [])

        rec = {
            "query": _clean_excel_text(query_match.group(1).strip()) if query_match else "",
            "timel": _clean_excel_text(time_match.group(1).strip()) if time_match else "",
            "是否正确l": _clean_excel_text(correct_match.group(1).strip()) if correct_match else "",
            "summarydata": _clean_excel_text(summarydata),
            "formatdata": _clean_excel_text(formatdata),
        }

        # 至少有 query 才算有效记录
        if rec["query"]:
            data_list.append(rec)

    if not data_list:
        print("未读取到有效数据，请检查 txt 文件格式。")
        return

    df = pd.DataFrame(
        data_list,
        columns=["query", "timel", "是否正确l", "summarydata", "formatdata"],
    )
    df.to_excel(excel_path, index=False, engine="openpyxl")

    print(f"转换完成：{excel_path}")
    print(f"共写入 {len(df)} 条记录")


if __name__ == "__main__":
    INPUT_TXT = "results_N.txt"
    OUTPUT_XLSX = "results_N.xlsx"
    txt_to_excel(INPUT_TXT, OUTPUT_XLSX)
