import sys, io, json, time, re
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import openpyxl
from openai import OpenAI

API_KEY  = "sk-87d4df94251f47049b1b67c5152ba0f1"
BASE_URL = "https://api.deepseek.com"
MODEL    = "deepseek-chat"

INPUT  = "data/老年人数据(1).xlsx"
OUTPUT = "data/老年人数据(1)_分类.xlsx"

import os
# 断点续跑：若输出文件已存在则从它读取，否则从原始输入读取
_LOAD = OUTPUT if os.path.exists(OUTPUT) else INPUT

# ── 分类体系（来自 分类体系表1_updated.xlsx）─────────────────────────────
SCHEME = """
【健康教育视角（E类）——来电者存在哪类健康知识缺口】
E1 患者治疗相关医学专业知识缺乏：不了解不同药物有效成分区别、用药剂量疗程规范、并发症后遗症风险，误将疾病自然进展归咎于医疗过失。
E2 患者一级预防知识缺失：缺乏疫苗种类/接种时机/费用政策知识；不掌握控烟/戒烟知识；对传染病预防措施、食品安全及公共卫生行为规范缺乏了解。
E3 患者三级预防知识缺乏：不了解高血压/糖尿病/心脑血管疾病的症状识别、日常监测及复诊规律；不掌握慢性病自我管理方法；不了解康复辅具购置与使用方式。
E4 患者卫生健康福利政策知识缺乏：不了解医保报销范围和流程；不清楚独生子女父母光荣证补办/补贴申领；对退休人员待遇申请条件和办理流程不熟悉。
E5 患者医院规则及信息知识缺乏：不清楚临床用血规定、医院可开展手术/检查项目；对配药限制（需本人到场、先门诊后配药）、收费标准、住院收治标准；对家庭医生签约/解约流程不熟悉。

【卫生资源提供视角（R类）——来电者反映的服务供给问题】
R1 医疗人员沟通能力低下、同理心差：医生/护士/药剂师态度冷漠、拒绝合理请求、未及时告知重要信息、推诿或冷落患者。
R2 医生诊断质量低下：漏诊、误诊、手术操作失误、住院期间用药或病情管理失误、虚开检查项目。
R3 上门医疗服务缺失：社区医疗机构无法提供上门换药/注射/导尿管更换等服务；家庭病床申请困难；上门服务信息不透明。
R4 一级预防缺失：公共场所控烟执法缺失；疫苗供应不稳定/接种点信息不透明；社区传染病防控及食品安全监管执行薄弱。
R5 三级医院卫生资源紧缺：住院床位紧张、专家号稀缺、急救车响应不及时、转诊流程繁琐延误救治。
R6 一级医院卫生资源短缺：基层机构候诊设施缺乏、常用药断货、家庭医生覆盖范围有限、取药窗口不足导致老年患者长时间排队。
"""

SYSTEM_PROMPT = f"""你是公共卫生研究助手，对12320卫生热线来电诉求进行双维度分类标注。

{SCHEME}

标注规则：
1. 仔细阅读诉求，抓住核心问题。
2. E类标签：选择最符合的一个或多个E类编号（E1–E5）。若无明显知识缺口（如纯投诉），E_labels 为空列表。
3. R类标签：选择最符合的一个或多个R类编号（R1–R6）。若无明显服务供给问题，R_labels 为空列表。
4. 每条诉求至少有一个非空标签列表。
5. 仅输出 JSON，不含其他文字。"""


def classify_text(client, text):
    user_msg = f"""对以下来电诉求进行分类标注，仅输出JSON：

诉求：{text}

格式：{{"E_labels": ["E1"], "R_labels": ["R3", "R6"]}}"""

    resp = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user",   "content": user_msg}
        ],
        temperature=0.1,
        max_tokens=100
    )
    content = resp.choices[0].message.content.strip()
    match = re.search(r'\{.*\}', content, re.DOTALL)
    if match:
        return json.loads(match.group())
    raise ValueError("无法解析JSON: " + content[:120])


def main():
    client = OpenAI(api_key=API_KEY, base_url=BASE_URL)

    wb = openpyxl.load_workbook(_LOAD)
    ws = wb.active

    # 添加表头（若尚未存在）
    if ws.cell(1, ws.max_column).value != "R类标签":
        ws.cell(1, ws.max_column + 1, "E类标签")
        ws.cell(1, ws.max_column + 1, "R类标签")

    col_e = ws.max_column - 1
    col_r = ws.max_column
    total = ws.max_row - 1
    errors = 0

    print(f"共 {total} 行，E列={col_e}，R列={col_r}")

    for row in range(2, ws.max_row + 1):
        text = ws.cell(row, 3).value
        idx  = row - 1

        # 已分类的行跳过
        if ws.cell(row, col_e).value not in (None, '', 'ERROR'):
            print(f"  [{idx:4d}/{total}] 已有标签，跳过")
            continue

        if not text:
            ws.cell(row, col_e, '')
            ws.cell(row, col_r, '')
            print(f"  [{idx:4d}/{total}] 空行，跳过")
            continue

        try:
            result = classify_text(client, str(text)[:800])
            e_str  = ', '.join(result.get('E_labels', []))
            r_str  = ', '.join(result.get('R_labels', []))
            ws.cell(row, col_e, e_str)
            ws.cell(row, col_r, r_str)
            print(f"  [{idx:4d}/{total}] E:[{e_str}]  R:[{r_str}]")

        except Exception as ex:
            errors += 1
            ws.cell(row, col_e, 'ERROR')
            ws.cell(row, col_r, 'ERROR')
            print(f"  [{idx:4d}/{total}] ERROR: {ex}")

        time.sleep(0.4)

        if idx % 20 == 0:
            wb.save(OUTPUT)
            print(f"  >> 进度保存 ({idx}/{total})")

    wb.save(OUTPUT)
    print(f"\n完成！共 {total} 行，出错 {errors} 行")
    print(f"输出文件：{OUTPUT}")


if __name__ == '__main__':
    main()
