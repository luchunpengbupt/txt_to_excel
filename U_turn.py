import pandas as pd
import re

def txt_to_excel(txt_path, excel_path="转换结果.xlsx"):
    data_list = []
    current_record = {
        "query": "",
        "tool": "",
        "model": "",
        "time": "",
        "回答内容": "",
        "是否正确": ""
    }

    # 读取文件（自动处理编码）
    try:
        with open(txt_path, "r", encoding="utf-8") as f:
            content = f.read()
    except:
        with open(txt_path, "r", encoding="gbk") as f:
            content = f.read()

    # 按条目分割（支持 ------------------------ 分隔线）
    entries = re.split(r'-{5,}', content)  # 5个以上横杠就分割

    for entry in entries:
        entry = entry.strip()
        if not entry:
            continue

        # 重置当前记录
        rec = {
            "query": "",
            "tool": "",
            "model": "",
            "time": "",
            "回答内容": "",
            "是否正确": ""
        }

        # 提取 query
        q_match = re.search(r'query\s*\[?\d*\]?\s*[:：]\s*(.*?)(\n|$)', entry, re.I)
        if q_match:
            rec["query"] = q_match.group(1).strip()

        # 提取 tool
        t_match = re.search(r'tool\s*[:：]\s*(.*?)(\n|$)', entry, re.I)
        if t_match:
            rec["tool"] = t_match.group(1).strip()

        # 提取 model
        m_match = re.search(r'model\s*[:：]\s*(.*?)(\n|$)', entry, re.I)
        if m_match:
            rec["model"] = m_match.group(1).strip()

        # 提取 time
        ti_match = re.search(r'time\s*[:：]\s*(.*?)(\n|$)', entry, re.I)
        if ti_match:
            rec["time"] = ti_match.group(1).strip()

        # 提取 是否正确
        corr_match = re.search(r'是否正确\s*[:：]\s*(.*?)(\n|$)', entry, re.I)
        if corr_match:
            rec["是否正确"] = corr_match.group(1).strip()

        # 提取回答内容（支持多行！）
        ans_match = re.search(r'回答内容\s*[:：]\s*(.*?)(?=\n是否正确|$)', entry, re.DOTALL | re.I)
        if ans_match:
            rec["回答内容"] = ans_match.group(1).strip()

        # 只要有 query 就保存
        if rec["query"]:
            data_list.append(rec)

    # 最终判断
    if not data_list:
        print("❌ 未读取到任何数据，请检查文件内容是否正确")
        return

    # 保存 Excel
    df = pd.DataFrame(data_list)
    df.to_excel(excel_path, index=False, engine="openpyxl")

    print(f"\n✅ 转换成功！")
    print(f"📊 共读取 {len(data_list)} 条数据")
    print(f"📄 文件已保存：{excel_path}")

# ====================== 运行 ======================
if __name__ == "__main__":
    INPUT_TXT = "results_U.txt"      # 你的文件名
    txt_to_excel(INPUT_TXT)