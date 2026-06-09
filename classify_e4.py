import sys, io, json, time, re, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import openpyxl
from openai import OpenAI

API_KEY  = "sk-87d4df94251f47049b1b67c5152ba0f1"
BASE_URL = "https://api.deepseek.com"
MODEL    = "deepseek-chat"

INPUT    = r"C:\SO2\data\E4记录.xlsx"
OUTPUT   = r"C:\SO2\data\E4记录_再分类.xlsx"
NO_MATCH = r"C:\SO2\data\E4记录_无匹配.xlsx"
SCHEME_F = r"C:\SO2\data\E4分类表.xlsx"

# 断点续跑：若输出文件已存在则从它读取
_LOAD = OUTPUT if os.path.exists(OUTPUT) else INPUT


def load_scheme(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            code = str(row[0]).strip()
            name = str(row[1]).strip()
            desc = str(row[2]).strip() if row[2] else ""
            rows.append((code, name, desc))
    return rows


def build_prompt(scheme_rows):
    valid_labels = [r[0] for r in scheme_rows]
    scheme_lines = "\n".join(
        code + " " + name + "：" + desc
        for code, name, desc in scheme_rows
    )
    label_list = "、".join(valid_labels)
    # 构造 JSON 格式示例（不使用 f-string，避免大括号转义问题）
    example1 = '{"label": "' + valid_labels[1] + '"}'
    example2 = '{"label": "无匹配"}'
    system = (
        "你是公共卫生研究助手，对12320卫生热线来电诉求进行细分分类。\n\n"
        "分类体系（共" + str(len(scheme_rows)) + "类）：\n"
        + scheme_lines + "\n\n"
        "分类规则：\n"
        "1. 仔细阅读诉求，抓住核心问题。\n"
        "2. 若符合某类，输出该类编号（" + label_list + "之一）。\n"
        "3. 若与所有类别均无明确对应关系，输出 无匹配。\n"
        "4. 只输出JSON，格式：" + example1 + " 或 " + example2 + "，不含任何其他文字。"
    )
    return system, valid_labels


def classify_text(client, system_prompt, valid_labels, text):
    user_msg = "请对以下诉求分类，只输出JSON：\n\n诉求：" + str(text)[:600]
    resp = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user",   "content": user_msg}
        ],
        temperature=0.1,
        max_tokens=30
    )
    content = resp.choices[0].message.content.strip()
    m = re.search(r'\{[^{}]+\}', content)
    if m:
        try:
            label = json.loads(m.group()).get('label', '无匹配')
            return label if label in valid_labels else '无匹配'
        except Exception:
            pass
    # 直接匹配编号（如模型直接输出 E2 而非 JSON）
    for lbl in valid_labels:
        if lbl in content:
            return lbl
    return '无匹配'


def main():
    scheme_rows = load_scheme(SCHEME_F)
    system_prompt, valid_labels = build_prompt(scheme_rows)

    print("有效分类编号：", valid_labels)
    print("System prompt 末尾：", system_prompt[-80:])

    client = OpenAI(api_key=API_KEY, base_url=BASE_URL)

    wb = openpyxl.load_workbook(_LOAD)
    ws = wb.active
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

    if headers[-1] != 'E4子类标签':
        ws.cell(1, ws.max_column + 1, 'E4子类标签')

    label_col = ws.max_column
    total = ws.max_row - 1
    errors = 0

    print(f"\n共 {total} 行，标签列={label_col}，加载自：{_LOAD}\n")

    for row in range(2, ws.max_row + 1):
        idx = row - 1
        existing = ws.cell(row, label_col).value

        if existing not in (None, '', 'ERROR'):
            if idx % 200 == 0:
                print(f"  [{idx:4d}/{total}] 已分类，跳过")
            continue

        text = ws.cell(row, 3).value
        if not text:
            ws.cell(row, label_col, '无匹配')
            continue

        try:
            label = classify_text(client, system_prompt, valid_labels, text)
            ws.cell(row, label_col, label)
            print(f"  [{idx:4d}/{total}] {label}  |  {str(text)[:65]}")
        except Exception as ex:
            errors += 1
            ws.cell(row, label_col, 'ERROR')
            print(f"  [{idx:4d}/{total}] ERROR: {ex}")

        time.sleep(0.4)

        if idx % 20 == 0:
            try:
                wb.save(OUTPUT)
                print(f"  >> 进度保存 ({idx}/{total})")
            except PermissionError:
                print(f"  >> 警告：文件被占用，跳过本次保存")

    wb.save(OUTPUT)
    print(f"\n分类完成，共 {total} 行，出错 {errors} 行")

    # 拆分无匹配记录
    headers_full = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    wb_no = openpyxl.Workbook()
    ws_no = wb_no.active
    ws_no.title = '无匹配记录'
    ws_no.append(headers_full)

    no_count = 0
    for row in range(2, ws.max_row + 1):
        lbl = ws.cell(row, label_col).value
        if lbl in ('无匹配', 'ERROR', None, ''):
            ws_no.append([ws.cell(row, c).value for c in range(1, ws.max_column + 1)])
            no_count += 1

    wb_no.save(NO_MATCH)
    print(f"已分类记录：{total - no_count} 行 → {OUTPUT}")
    print(f"无匹配记录：{no_count} 行 → {NO_MATCH}")


if __name__ == '__main__':
    main()
