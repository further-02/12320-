import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ── 颜色定义 ──────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", fgColor="2F5496")  # 深蓝
A_FILL        = PatternFill("solid", fgColor="D6E4F0")  # 浅蓝
B_FILL        = PatternFill("solid", fgColor="E8F5E9")  # 浅绿
SUBHEAD_FONT  = Font(bold=True, color="FFFFFF", size=11)
LABEL_FONT    = Font(bold=True, size=10)
BODY_FONT     = Font(size=10)
WRAP          = Alignment(wrap_text=True, vertical="top")
CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=True)

thin = Side(style="thin", color="BBBBBB")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def set_cell(ws, row, col, value, font=None, fill=None, align=None, border=None):
    c = ws.cell(row, col, value)
    if font:   c.font   = font
    if fill:   c.fill   = fill
    if align:  c.alignment = align
    if border: c.border = border
    return c

# ══════════════════════════════════════════════════════
# 表1：A类（健康教育角度）
# ══════════════════════════════════════════════════════
ws_a = wb.active
ws_a.title = "A类-健康教育角度"

# 列宽
col_widths = [8, 28, 36, 40, 36]
cols = ["编号", "类目名称", "含义（知识缺口）", "数据中典型例子", "文献依据"]
for i, (w, h) in enumerate(zip(col_widths, cols), 1):
    ws_a.column_dimensions[get_column_letter(i)].width = w

# 总标题行
ws_a.merge_cells("A1:E1")
set_cell(ws_a, 1, 1,
         "A类分类条目——健康教育角度（来电者存在哪类健康知识缺口）",
         font=SUBHEAD_FONT, fill=HEADER_FILL, align=CENTER, border=BORDER)
ws_a.row_dimensions[1].height = 28

# 表头行
for i, h in enumerate(cols, 1):
    set_cell(ws_a, 2, i, h,
             font=Font(bold=True, size=10),
             fill=PatternFill("solid", fgColor="BDD7EE"),
             align=CENTER, border=BORDER)
ws_a.row_dimensions[2].height = 22

# 数据行
a_data = [
    ("A1", "卫生政策与福利知识",
     "对计划生育奖励、退休补贴、独生子女证办理等政策规定不了解，无法自主获取应得福利",
     "大量关于独生子女证补办、960元/5000元奖励、退休补贴领取条件的来电咨询",
     "谭天宇（12320十大主题之"计划生育"）；魏晓敏（2009年上海市民健康教育需求调查）"),
    ("A2", "就医流程与机构选择知识",
     "不知道去哪家医院、哪个科室，不了解挂号、转诊、绿色通道等就医流程",
     ""头痛去哪家医院"、"老人坐飞机要哪家医院出证明"、"高龄老人就医绿色通道"",
     "谭天宇（"寻医问药"居十大主题之首）；和红（老年人基层卫生服务就诊行为研究）"),
    ("A3", "慢性病管理与用药知识",
     "不了解慢性病药物使用规则、用量限制、可配药范围，缺乏自我管理能力",
     ""波立维只能开一盒7粒"、"艾斯能为什么停用"、帮老人配心脏病药被拒",
     "张林（聚类分析中"用药安全知识"需求率52.9%）；左少妹（用药知识为五大健康教育需求之一）；欧阳文婷（慢性病患病率52.7%是卫生服务需求核心）"),
    ("A4", "老年照护与失能照料知识",
     "不了解老年痴呆、骨折、失能等照护路径，不清楚家庭护理和机构入住的获取途径",
     ""老年痴呆老人有无家庭医生服务"、"精神老人去哪里鉴定"、"89岁老人如何申请上门服务"",
     "张林（"日间护理中心"需求率67.4%，居第二位）；刘慧君（长期照料是供需不匹配最突出领域）；景丽伟（社区慢性病老年人家庭访视护理需求分类）"),
    ("A5", "预防保健与疫苗知识",
     "对疫苗接种适应症、接种程序、接种资格及免费政策不了解",
     "流感疫苗/肺炎疫苗接种地点及资格咨询；"65岁以上是否可以免费接种肺炎疫苗"",
     "谭天宇（"免疫接种"列十大主题）；左少妹（"预防知识"为五大健康教育需求之一）"),
    ("A6", "公共卫生与健康环境知识",
     "不了解公共场所健康权利、控烟法规的覆盖范围和执行机制",
     "公园茶室内吸烟投诉、医院内吸烟投诉、居民楼公共区域违规吸烟",
     "谭天宇（"环境卫生"列十大主题）；彭晓辉（公共健康教育方式的政府主导必要性）"),
    ("A7", "急救与突发事件处置知识",
     "不了解家庭急救措施、如何正确呼叫救护车，不清楚急救后的转诊和后续处置流程",
     "骨折后如何就医、救护车返程被拒投诉、120操作规范咨询",
     "张林（"建立社区家庭急救呼叫系统"需求率66.1%，居第三位）；左少妹（急救知识为五大健康教育需求之一）"),
]

for i, row in enumerate(a_data, 3):
    ws_a.row_dimensions[i].height = 56
    for j, val in enumerate(row, 1):
        set_cell(ws_a, i, j, val,
                 font=LABEL_FONT if j == 1 else BODY_FONT,
                 fill=A_FILL,
                 align=WRAP, border=BORDER)

# ══════════════════════════════════════════════════════
# 表2：B类（卫生资源提供角度）
# ══════════════════════════════════════════════════════
ws_b = wb.create_sheet("B类-卫生资源提供角度")

col_widths_b = [8, 30, 36, 40, 36]
for i, w in enumerate(col_widths_b, 1):
    ws_b.column_dimensions[get_column_letter(i)].width = w

ws_b.merge_cells("A1:E1")
set_cell(ws_b, 1, 1,
         "B类分类条目——卫生资源提供角度（来电者需要获取哪类卫生服务）",
         font=SUBHEAD_FONT, fill=PatternFill("solid", fgColor="375623"),
         align=CENTER, border=BORDER)
ws_b.row_dimensions[1].height = 28

for i, h in enumerate(cols, 1):
    set_cell(ws_b, 2, i, h,
             font=Font(bold=True, size=10),
             fill=PatternFill("solid", fgColor="C6EFCE"),
             align=CENTER, border=BORDER)
ws_b.row_dimensions[2].height = 22

b_data = [
    ("B1", "政策兑现与行政办理服务",
     "计划生育奖励、独生子女证补办等政府行政服务渠道不畅，来电者无法顺利完成申领或办理",
     "独生子女证遗失补办、退休一次性奖励领取、原单位不配合办理",
     "谭天宇（"计划生育"为12320十大主题之一）；广州12320研究（求助类工单占比最高）"),
    ("B2", "就医导航与转诊服务",
     "缺乏专业就医指引，无法找到合适的医疗机构、科室或转诊渠道",
     ""95岁老人精神问题去什么医院"、"哪家医院可以上门治疗"、"头痛哪家医院擅长"",
     "谭天宇（"寻医问药"为十大主题首位）；和红（近42%老年人生小病选择基层就诊，但指引不足）"),
    ("B3", "社区基层医疗服务",
     "基层卫生服务中心服务能力不足、信息不透明，来电者无法确认其提供的具体服务项目",
     ""社区卫生服务中心有没有家庭医生"、"附近哪里有社区康复中心"",
     "和红（49.82%老年人有基层卫生服务需求）；刘慧君（上门看病/送药是供需不匹配的突出领域）"),
    ("B4", "上门诊疗与居家护理服务",
     "行动不便老人需要上门看病、打针、换药、输液等居家医疗服务，但渠道缺乏或信息不明",
     ""奶奶晕车无法去医院如何补牙"、"癌症老人能否请家庭医生上门挂盐水"、"活动不便老人哪里有上门打针"",
     "刘慧君（上门看病/送药是最主要供需缺口）；张林（"定期上门入户服务"为基础需求类之一）；景丽伟（家庭访视护理需求分类研究）"),
    ("B5", "药品配置与用药保障服务",
     "慢性病用药配额受限、药品可及性不足，无法按需配取维持治疗所需药物",
     ""心脏病药只能开一盒（7粒）够一周"、慢性病长期用药配药受限",
     "谭天宇（"收费"、"配药不方便"列投诉主因）；欧阳文婷（慢性病是最主要卫生服务需求）"),
    ("B6", "长期照护与机构养老服务",
     "无法找到合适的长期住院、养老机构或日间照护资源，长期照料需求无处对接",
     ""老年痴呆老人哪家医院可以长期住院"、"母亲出院能否入住老年医院"、"家庭病床申请"",
     "刘慧君（长期照料是供需适配最突出的不平衡领域）；张林（日间护理中心需求率67.4%）；黄启原（机构养老需求研究）"),
    ("B7", "预防接种服务",
     "疫苗接种信息不对称、接种渠道获取困难，老年人无法顺利享有免费接种福利",
     "流感/肺炎疫苗接种地点及资格咨询；"哪个社区医院可以打疫苗"",
     "谭天宇（"免疫接种"列十大主题）；广州12320研究（疫苗接种为2021年求助工单首位诉求）"),
    ("B8", "急救与紧急转运服务",
     "急救响应时效不足、救护车服务质量问题，来电者对急救服务的合理使用存在困惑",
     "救护车返程被拒投诉、急救等待时间过长、120操作规范投诉",
     "谭天宇（"救护车"列十大主题，"救护车等待时间长"为主要投诉内容）"),
    ("B9", "医疗服务监督与投诉处理",
     "对医院服务质量、乱收费、不当操作的投诉缺乏有效反映渠道，诉求无处落实",
     "医院强制手术投诉、麻醉费用纠纷、救护车操作投诉、医生行为投诉",
     "谭天宇（"服务态度"为12320十大主题之首，"医疗纠纷"亦在列）"),
    ("B10", "公共健康环境执法服务",
     "公共场所禁烟等卫生法规执行不到位，来电者反映投诉但未见有效处置",
     "公园茶室吸烟长期存在无人制止、医院内吸烟、居民楼公共区域违规吸烟",
     "谭天宇（"环境卫生"列十大主题）；论文初稿（"社区控烟环境投诉"为公共卫生类主要诉求）"),
]

for i, row in enumerate(b_data, 3):
    ws_b.row_dimensions[i].height = 56
    for j, val in enumerate(row, 1):
        set_cell(ws_b, i, j, val,
                 font=LABEL_FONT if j == 1 else BODY_FONT,
                 fill=B_FILL,
                 align=WRAP, border=BORDER)

# ══════════════════════════════════════════════════════
# 表3：使用说明
# ══════════════════════════════════════════════════════
ws_c = wb.create_sheet("使用说明")
ws_c.column_dimensions["A"].width = 16
ws_c.column_dimensions["B"].width = 70

ws_c.merge_cells("A1:B1")
set_cell(ws_c, 1, 1, "双维度分类体系使用说明",
         font=SUBHEAD_FONT, fill=HEADER_FILL, align=CENTER, border=BORDER)
ws_c.row_dimensions[1].height = 28

instructions = [
    ("标注原则",
     "每条诉求打两套标签：一个或多个A类标签（健康教育角度）+ 一个或多个B类标签（卫生资源提供角度）"),
    ("多标签规则",
     "同一条诉求若同时涉及多个知识缺口或服务缺口，可标注多个A类和/或多个B类，标签间用逗号分隔"),
    ("歧义处理",
     "若诉求内容模糊、无法确定归类，或可跨多个主类别，标记为歧义=是，并在歧义说明列注明原因"),
    ("无关内容",
     "若来电内容与卫生健康完全无关，A类和B类均填空，歧义说明注明"内容无关""),
    ("标注示例1",
     '诉求："奶奶晕车无法去医院补牙，有无其他方法" → A2（不了解就医替代途径）+ B4（缺乏上门诊疗服务）'),
    ("标注示例2",
     '诉求："独生子女证遗失，退休时如何补办" → A1（不了解政策办理流程）+ B1（行政办理服务获取困难）'),
    ("标注示例3",
     '诉求："老年痴呆父亲有时打人，哪家医院可以长期收治" → A4（不了解失能照护途径）+ B6（长期照护服务缺乏）'),
    ("论文应用",
     "A类标签分布 → 支撑"健康教育干预建议"章节；B类标签分布 → 支撑"卫生资源配置建议"章节"),
]

for i, (key, val) in enumerate(instructions, 2):
    ws_c.row_dimensions[i].height = 40
    set_cell(ws_c, i, 1, key,
             font=Font(bold=True, size=10),
             fill=PatternFill("solid", fgColor="EEF2FF"),
             align=WRAP, border=BORDER)
    set_cell(ws_c, i, 2, val,
             font=BODY_FONT,
             align=WRAP, border=BORDER)

OUTPUT = "data/分类体系说明.xlsx"
wb.save(OUTPUT)
print(f"已生成：{OUTPUT}")
