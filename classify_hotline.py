import sys, io, json, time, re
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import openpyxl
from openai import OpenAI

API_KEY = "sk-c98892bc449d43c685852cd233ee1255"
BASE_URL = "https://api.deepseek.com"
MODEL = "deepseek-chat"

SYSTEM_PROMPT = """你是公共卫生研究助手，对上海市12320卫生热线老年人来电诉求进行双维度分类标注。

【A类：健康教育角度——来电者存在哪类健康知识缺口】
A1 卫生政策与福利知识：对计划生育奖励、退休补贴、证件办理等政策规定不了解
A2 就医流程与机构选择知识：不知道去哪家医院、哪个科室、如何挂号转诊
A3 慢性病管理与用药知识：对慢性病药物使用规则、用量、可及性不了解
A4 老年照护与失能照料知识：对老年痴呆照护、家庭护理、机构入住途径不了解
A5 预防保健与疫苗知识：对疫苗接种适应症、程序、可及性不了解
A6 公共卫生与健康环境知识：对公共场所健康权利、控烟法规执行机制不了解
A7 急救与突发事件处置知识：对家庭急救措施、救护车呼叫、转诊流程不了解

【B类：卫生资源提供角度——来电者需要获取哪类卫生服务】
B1 政策兑现与行政办理服务：计划生育奖励、证件补办等行政服务渠道不畅
B2 就医导航与转诊服务：缺乏就医指引，不知合适医疗机构或科室
B3 社区基层医疗服务：基层卫生服务中心能力不足或信息不透明
B4 上门诊疗与居家护理服务：行动不便老人需要上门看病、打针、换药等服务
B5 药品配置与用药保障服务：慢性病用药配额受限、药品可及性不足
B6 长期照护与机构养老服务：需要寻找长期住院、养老机构或日间照护资源
B7 预防接种服务：疫苗接种信息不对称、接种渠道获取困难
B8 急救与紧急转运服务：急救响应时效、救护车服务质量问题
B9 医疗服务监督与投诉处理：对医院服务质量、乱收费、不当操作投诉无处反映
B10 公共健康环境执法服务：公共场所禁烟等卫生法规执行不到位

标注规则：
1. 每条诉求可同时标注多个A类和多个B类标签
2. 若诉求分类存在明显歧义（内容模糊、可跨多个主类别），将 ambiguous 设为 true 并在 reason 中说明
3. 若内容与卫生健康完全无关，A_labels 和 B_labels 均设为空列表
4. 仅输出 JSON，不含其他文字"""


def classify_text(client, text):
    user_msg = f"""对以下来电诉求进行分类标注，仅输出JSON：

诉求：{text}

格式：{{"A_labels": ["A1"], "B_labels": ["B2", "B5"], "ambiguous": false, "reason": ""}}"""

    resp = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_msg}
        ],
        temperature=0.1,
        max_tokens=300
    )
    content = resp.choices[0].message.content.strip()
    # 提取 JSON 块
    match = re.search(r'\{.*\}', content, re.DOTALL)
    if match:
        return json.loads(match.group())
    raise ValueError("无法解析JSON: " + content[:120])


def process_sheet(client, ws, sheet_name):
    max_col = ws.max_column
    # 只在表头行没有这些列时才添加
    if ws.cell(1, max_col).value != '歧义说明':
        ws.cell(1, max_col + 1, 'A类标签')
        ws.cell(1, max_col + 2, 'B类标签')
        ws.cell(1, max_col + 3, '歧义标注')
        ws.cell(1, max_col + 4, '歧义说明')
        max_col = ws.max_column  # 更新列数

    total = ws.max_row - 1
    errors = 0

    for row in range(2, ws.max_row + 1):
        text = ws.cell(row, 3).value
        idx  = row - 1

        if not text:
            ws.cell(row, max_col - 3, '')
            ws.cell(row, max_col - 2, '')
            ws.cell(row, max_col - 1, '否')
            ws.cell(row, max_col,     '原文为空')
            print(f"  [{idx:3d}/{total}] 空行，跳过")
            continue

        try:
            result = classify_text(client, str(text)[:800])
            a_str  = ', '.join(result.get('A_labels', []))
            b_str  = ', '.join(result.get('B_labels', []))
            amb    = '是' if result.get('ambiguous') else '否'
            reason = result.get('reason', '')

            ws.cell(row, max_col - 3, a_str)
            ws.cell(row, max_col - 2, b_str)
            ws.cell(row, max_col - 1, amb)
            ws.cell(row, max_col,     reason)
            print(f"  [{idx:3d}/{total}] A:[{a_str}]  B:[{b_str}]  歧义:{amb}")

        except Exception as e:
            errors += 1
            ws.cell(row, max_col - 3, 'ERROR')
            ws.cell(row, max_col - 2, 'ERROR')
            ws.cell(row, max_col - 1, '是')
            ws.cell(row, max_col,     f'错误: {e}')
            print(f"  [{idx:3d}/{total}] ERROR: {e}")

        time.sleep(0.4)

    print(f"  [{sheet_name}] 完成：{total} 行，出错 {errors} 行")
    return errors


def main():
    client = OpenAI(api_key=API_KEY, base_url=BASE_URL)

    INPUT  = 'data/老年人数据_抽样结果.xlsx'
    OUTPUT = 'data/老年人数据_抽样结果_分类.xlsx'

    wb = openpyxl.load_workbook(INPUT)
    total_errors = 0

    for sheet_name in wb.sheetnames:
        print(f"\n===== 处理表：{sheet_name} =====")
        ws = wb[sheet_name]

        # 添加表头（如果尚未添加）
        max_col = ws.max_column
        ws.cell(1, max_col + 1, 'A类标签')
        ws.cell(1, max_col + 2, 'B类标签')
        ws.cell(1, max_col + 3, '歧义标注')
        ws.cell(1, max_col + 4, '歧义说明')
        max_col += 4

        total = ws.max_row - 1
        errors = 0

        for row in range(2, ws.max_row + 1):
            text = ws.cell(row, 3).value
            idx  = row - 1

            if not text:
                ws.cell(row, max_col - 3, '')
                ws.cell(row, max_col - 2, '')
                ws.cell(row, max_col - 1, '否')
                ws.cell(row, max_col,     '原文为空')
                print(f"  [{idx:3d}/{total}] 空行，跳过")
                continue

            try:
                result = classify_text(client, str(text)[:800])
                a_str  = ', '.join(result.get('A_labels', []))
                b_str  = ', '.join(result.get('B_labels', []))
                amb    = '是' if result.get('ambiguous') else '否'
                reason = result.get('reason', '')

                ws.cell(row, max_col - 3, a_str)
                ws.cell(row, max_col - 2, b_str)
                ws.cell(row, max_col - 1, amb)
                ws.cell(row, max_col,     reason)
                print(f"  [{idx:3d}/{total}] A:[{a_str}]  B:[{b_str}]  歧义:{amb}")

            except Exception as e:
                errors += 1
                ws.cell(row, max_col - 3, 'ERROR')
                ws.cell(row, max_col - 2, 'ERROR')
                ws.cell(row, max_col - 1, '是')
                ws.cell(row, max_col,     f'错误: {e}')
                print(f"  [{idx:3d}/{total}] ERROR: {e}")

            time.sleep(0.4)

            if idx % 20 == 0:
                wb.save(OUTPUT)
                print(f"  >> 进度保存 ({sheet_name} {idx}/{total})")

        total_errors += errors
        wb.save(OUTPUT)
        print(f"  [{sheet_name}] 完成：{total} 行，出错 {errors} 行")

    print(f"\n全部完成！三张表共出错 {total_errors} 行")
    print(f"输出文件：{OUTPUT}")


if __name__ == '__main__':
    main()
