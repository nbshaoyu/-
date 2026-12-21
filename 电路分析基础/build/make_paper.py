# -*- coding: utf-8 -*-
"""生成《工程伦理》结课小论文 Word 文档（按课程格式要求排版）。"""
import re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = r"C:\Users\ZhangGuangTao\Desktop\学习\电路分析基础\电子信息工程学院-智能测控工程-张广涛-2025007302-工程伦理小论文.docx"

TITLE = "自动驾驶事故中的责任归属与工程师职业伦理"
SUBTITLE = "——以2018年Uber自动驾驶致死事故为例"

COVER = [
    ("课程名称", "工程伦理"),
    ("学　　院", "电子信息工程学院"),
    ("专　　业", "智能测控工程"),
    ("姓　　名", "张广涛"),
    ("学　　号", "2025007302"),
    ("年　　级", "大二"),
    ("提交日期", "2026年12月20日"),
]

ABSTRACT = (
    "自动驾驶技术正从实验室走向公共道路，算法开始接管原本属于驾驶员的判断与操作。"
    "2018年美国亚利桑那州Uber自动驾驶测试车撞击行人致死事故，暴露出感知缺陷、安全员失职、"
    "企业安全文化薄弱与监管缺位相互叠加的伦理风险。本文在梳理事故关键事实的基础上，从责任伦理、"
    "安全优先、风险—收益、知情同意和利益相关者等视角，分析人机责任如何分配、公众知情同意为何不足"
    "以及技术是否价值中立，并从工程师、企业、行业与监管四个层面提出对策，"
    "结合智能测控工程专业反思未来工程师的伦理自觉。"
)

KEYWORDS = "工程伦理；自动驾驶；责任归属；安全优先；知情同意"

BODY = [
    ("h1", "1 引言"),
    ("p", "近年来，传感器、高精度地图与人工智能算法的成熟，推动汽车驾驶由“人机共驾”向“机器主导”演进。"
          "按照《汽车驾驶自动化分级》和SAE J3016的定义，高级别驾驶自动化系统在设计运行范围内可以替代驾驶员"
          "完成部分甚至全部动态驾驶任务[2-3]，这意味着事故发生后，决策链条中出现了并不在事故现场的责任者——"
          "编写感知、决策与控制程序的工程师及其所在企业。"),
    ("p", "2018年3月18日夜，美国亚利桑那州坦佩市发生全球首起自动驾驶测试车致行人死亡事故，"
          "美国国家运输安全委员会（NTSB）于2019年发布正式调查报告[1]。在国内，辅助驾驶功能引发的交通事故"
          "同样让公众质疑系统的能力边界与企业的宣传口径。"
          "技术可以迭代，生命却无法重来：当车辆的控制权部分交给算法，安全责任应当在工程师、企业、使用者与"
          "监管者之间如何分配？工程师又应以何种伦理立场参与系统设计？这是本文试图回答的核心问题。"),

    ("h1", "2 案例事实梳理"),
    ("p", "2018年3月18日晚9时58分，一辆由Uber先进技术集团改装的沃尔沃XC90测试车，在坦佩市北米尔大道"
          "以约72公里/小时的速度行驶。行人伊莱恩·赫茨伯格推着自行车"
          "在没有人行横道的位置横穿道路。车辆的感知系统在撞击前5.6秒就发现了她，但直到碰撞发生都未能"
          "将她准确识别为行人，也未能预测其行进轨迹；当系统判断碰撞即将发生时，情况已经超出其制动设计的"
          "响应范围[1]。"),
    ("p", "更值得追问的是系统的设计逻辑。该测试系统在设计上排除了为缓解碰撞而自动紧急制动的功能，"
          "转而依赖车内安全员的介入；调查还表明，车辆原有的自动紧急制动功能在改装中被关闭。事发时，"
          "安全员长时间低头看位于中控台下方的手机，直到撞击前约1秒才把视线移回路面，撞击前0.02秒才开始"
          "向左转向，但已无法避免碰撞，车辆以约63公里/小时的速度撞上行人，赫茨伯格经抢救无效死亡[1]。"),
    ("p", "NTSB认定，事故的可能原因是安全员因观看手机而分心，未能持续监控道路环境和自动驾驶系统的运行；"
          "促成因素包括Uber先进技术集团安全风险评估程序不足、对安全员的监督无效、缺乏应对自动化自满的机制，"
          "这些都源于其不健全的安全文化；此外，行人在人行横道外横穿道路且体内含影响感知与判断的药物，"
          "亚利桑那州交通部门的监管也不充分[1]。可见事故并非单一错误所致，"
          "而是感知局限、设计取舍、人员管理、企业文化与监管缺位共同作用的结果。"),

    ("h1", "3 伦理分析"),
    ("h2", "3.1 安全优先与风险—收益的失衡"),
    ("p", "工程伦理的一条基本底线是安全优先，即在可预见的人身伤害面前，效率和成本应当让位于人的生命。"
          "自动驾驶研发包含减少交通事故、提升效率等公共收益，但这些收益只有在系统可靠、安全冗余充分时"
          "才能成立。Uber事故中，测试系统在设计上不支持自动紧急制动，原车的相关功能也在改装中"
          "被关闭，这本质上是把“避免误制动、保证乘坐体验”排在“兜底保护行人”之前。让尚未经过充分验证的"
          "技术进入公共道路，等于让不特定的公众承担企业创新的风险。按照风险—收益原则，谁从创新中获益，"
          "谁就应当承担相应风险，并证明剩余风险处于公众可接受的"
          "范围内；而事故中的企业既未证明这一点，也未给公众留下事先选择的机会。"),
    ("h2", "3.2 责任分散与人机责任的分配"),
    ("p", "责任伦理强调行为者应当对自身行为可预见的后果负责，当技术后果具有不确定性和长远性时更应保持"
          "审慎[4]。一次碰撞往往是算法设计、传感器性能、安全员操作、企业管理与道路环境共同作用的结果，"
          "责任分散在一条很长的链条上，容易出现“人人有责、无人负责”的困境。"),
    ("p", "NTSB认定安全员负主要责任，但把原因完全归结为个人失职并不全面。安全员长时间"
          "看手机，固然违反操作规定，但企业的人员选拔、注意力监测和轮班管理同样存在缺失；更根本的是，"
          "设计者明知车辆只能提示而不能自动刹停，却仍把避免碰撞的希望几乎全部寄托在安全员身上，这种分工"
          "默认了操作者能始终高度警觉，高估了人的可靠性，也回避了设计者应承担的注意义务。合理的人机责任"
          "分配应遵循“能力与控制相匹配”的原则：谁掌握控制权、谁从系统中获益，谁就应当承担相应责任；"
          "设计者也不能通过把操作者放在监控席上来免除自己对失效模式的责任。"),
    ("h2", "3.3 知情同意的缺失与技术价值偏向"),
    ("p", "知情同意是医学伦理的核心原则，在工程活动中同样适用。自动驾驶测试进入公共道路，意味着行人"
          "和其他车辆面临一种自己并未同意承担的风险；乘客在使用辅助驾驶功能时，也未必清楚系统的能力边界。"
          "如果企业宣传把“辅助驾驶”描述得接近“自动驾驶”，用户就容易放松警惕，把本应保持的监控责任交给"
          "机器，而系统在无法处理的情况出现时又难以给出明确的接管预期。这种信息不对称使风险承受者的同意"
          "变得模糊而滞后。真正的知情同意至少要求三点：企业如实披露系统的适用场景与失效条件，监管者公开"
          "测试区域与安全记录，使用者获得清晰无歧义的能力告知和培训。缺少这些，公众的信任便只是"
          "被营销塑造出来的信任。"),
    ("p", "工程伦理讨论中常有“技术只是工具、本身没有价值”的说法，但自动驾驶系统把“遇到行人应当让行”"
          "“无法确定时应当减速”等价值判断写进了感知阈值、分类规则和决策逻辑，代码并不中立。Uber系统的"
          "感知模块始终未能把横穿道路的行人稳定识别为行人，说明其对“非标准行人”的先验假设不足；自动"
          "紧急制动被排除在测试系统设计之外，也说明安全目标让位于体验目标。这些都是设计者在"
          "资源、时间与市场压力下作出的价值选择。因此，讨论工程师责任不能止步于“我们只是按需求实现功能”，"
          "工程技术人员有义务识别设计中隐含的价值取舍，并在发现安全底线被突破时提出异议。"),
    ("h2", "3.4 利益相关者视角下的责任网络"),
    ("p", "从利益相关者视角看，自动驾驶项目涉及企业、工程师、安全员、乘客、行人与其他交通参与者、"
          "监管部门以及社会公众。各方利益并不天然一致：企业有抢占市场的压力，工程师受项目进度约束，"
          "安全员处在低关注、高疲劳的岗位，公众则在毫不知情的情况下承受风险。伦理分析不能只追问"
          "“谁撞了人”，还要追问各方是否履行了与自身权力相匹配的责任：企业是否营造了安全优先的文化，工程师"
          "是否尽到了专业审慎义务，监管者是否设定了与风险等级相称的准入门槛。事故调查表明，制度与文化层面"
          "的缺口往往比某一处代码错误更能解释灾难的发生[1][7]。"),

    ("h1", "4 对策与启示"),
    ("h2", "4.1 工程师个人层面"),
    ("p", "作为系统设计与实现的一线人员，工程师首先要守住安全优先的底线，在需求评审和测试验证中主动识别"
          "失效模式，对功能边界保持诚实，不参与夸大能力的宣传；其次要保持独立判断，当上级要求关闭安全冗余"
          "或压缩必要测试时，通过内部伦理审查、技术异议乃至举报渠道表达不同意见；最后要做好风险沟通，"
          "把系统的能力边界向管理者和用户讲清楚。"),
    ("h2", "4.2 企业制度层面"),
    ("p", "企业应建立真正有效的安全文化，而不是把安全停留在口号上：设置独立于研发进度考核的安全负责人，"
          "保障安全冗余不被“体验优化”随意裁剪，完善安全员的选拔、培训、轮班与注意力监测，如实记录并公开"
          "事故数据；同时设立伦理审查委员会，对涉及公共安全的功能变更拥有否决权。"),
    ("h2", "4.3 行业规范层面"),
    ("p", "行业组织应加快制定自动驾驶安全测试与评估规范，明确设计运行范围、接管响应时限、失效安全策略和"
          "第三方测试要求，推动事故数据记录装置的统一标准，使不同企业的安全水平可以比较、可以验证。"),
    ("h2", "4.4 法律监管层面"),
    ("p", "监管部门应按风险等级设置准入和持续监管要求，明确测试与运营阶段的产品责任、运营者责任和保险机制，"
          "要求企业事先披露测试区域与安全措施，事故后由独立机构调查并公开结论；对涉及公众安全的重大缺陷，"
          "建立强制报告与召回制度，并逐步完善自动驾驶的法律准入规则[6]。"),
    ("h2", "4.5 结合专业的反思"),
    ("p", "智能测控工程专业学习传感器、信号处理、自动控制与嵌入式系统，恰好处在“感知—决策—执行”链条上。"
          "测量有量程、有误差、有不确定度，控制系统有稳定性边界和失效模式，这些课堂概念落到道路上就是人的"
          "生命安全。Uber事故提醒我，传感器的误识别不是纸面上的误差曲线，而是必须用冗余设计和失效安全机制"
          "去兜底的现实风险。将来走上工程岗位，我希望不仅能把系统“做出来”，更能对它的边界和"
          "后果负责，把安全优先内化为职业习惯。"),

    ("h1", "5 结论"),
    ("p", "Uber自动驾驶事故不是一起简单的交通意外，而是技术能力、企业安全文化、监管制度与公众信任共同失守"
          "的结果。它表明，当算法进入公共空间，工程师的责任就不再局限于“按需求完成设计”，而延伸到对可预见"
          "风险的审慎评估、对能力边界的诚实告知和对安全底线的坚持。安全优先不是对创新的否定，而是创新能够"
          "被社会长期接受的前提；企业只有把安全冗余和制度约束视为不可交易的成本，监管只有与技术水平同步"
          "演进，公众的知情同意才可能真实有效。对工科学生而言，工程伦理不是一门考完即忘的课程，而是未来"
          "每一次设计决策中的自我约束。联系智能测控专业，我们测量的每一个物理量、设计的每一个控制环节，"
          "最终都服务于人，把人的安全放在效率与利益之前，正是工程师职业尊严的来源。"),
]

REFERENCES = [
    "National Transportation Safety Board. Collision Between Vehicle Controlled by Developmental Automated "
    "Driving System and Pedestrian, Tempe, Arizona, March 18, 2018: NTSB/HAR-19/03[R]. Washington, D.C.: "
    "National Transportation Safety Board, 2019.",
    "国家市场监督管理总局, 国家标准化管理委员会. 汽车驾驶自动化分级: GB/T 40429—2021[S]. 北京: 中国标准出版社, 2021.",
    "SAE International. Taxonomy and Definitions for Terms Related to Driving Automation Systems for On-Road "
    "Motor Vehicles: J3016_202104[S]. Warrendale, PA: SAE International, 2021.",
    "汉斯·约纳斯. 责任原理：现代技术文明伦理学的尝试[M]. 方秋明, 译. 香港: 世纪出版, 2013.",
    "樊春良, 吴逸菲. 人工智能伦理治理的三维分析框架：核心要素、创新过程与主体责任[J]. 自然辩证法研究, "
    "2023, 39(10): 18-24.",
    "王莹. 自动驾驶法律准入问题研究：路线、挑战与方案[J]. 中国人民大学学报, 2021, 35(6): 141-154.",
    "贾开, 赵彩莲. 智能驾驶汽车产业的治理：发展、规制与公共政策选择[J]. 电子政务, 2018(3): 12-21.",
]


# ----------------------------------------------------------------------------
# 字体与段落工具
# ----------------------------------------------------------------------------
SONG = "宋体"
HEI = "黑体"
TNR = "Times New Roman"


def set_run(run, east=SONG, size=12, bold=False):
    """设置 run 的中英文字体：中文 east，英文/数字 Times New Roman。"""
    run.font.name = TNR
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), TNR)
    rFonts.set(qn("w:hAnsi"), TNR)
    rFonts.set(qn("w:cs"), TNR)
    rFonts.set(qn("w:eastAsia"), east)


def set_style_font(style, east=SONG, size=12, bold=False):
    style.font.name = TNR
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), TNR)
    rFonts.set(qn("w:hAnsi"), TNR)
    rFonts.set(qn("w:cs"), TNR)
    rFonts.set(qn("w:eastAsia"), east)


def first_line_2chars(p):
    """首行缩进 2 字符（同时写 firstLineChars 与 twips 回退值）。"""
    p.paragraph_format.first_line_indent = Pt(24)
    ind = p._p.pPr.find(qn("w:ind"))
    if ind is not None:
        ind.set(qn("w:firstLineChars"), "200")


def body_para(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    first_line_2chars(p)
    r = p.add_run(text)
    set_run(r, SONG, 12)
    return p


def h1(doc, text, page_break=False, centered=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    if page_break:
        pf.page_break_before = True
    r = p.add_run(text)
    set_run(r, HEI, 15)  # 小三
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run(r, HEI, 14)  # 四号
    return p


def set_sect_margins(section):
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.0)


def insert_sectpr_child(sectPr, el, before_tags=("w:docGrid", "w:printerSettings", "w:sectPrChange")):
    for tag in before_tags:
        node = sectPr.find(qn(tag))
        if node is not None:
            node.addprevious(el)
            return
    sectPr.append(el)


def add_page_field(paragraph):
    """在段落中插入 PAGE 域（带缓存显示值 1）。"""
    run = paragraph.add_run()
    set_run(run, SONG, 10.5)
    r = run._element
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r.append(fld_begin)
    r.append(instr)
    r.append(fld_sep)
    r.append(t)
    r.append(fld_end)


# ----------------------------------------------------------------------------
# 生成文档
# ----------------------------------------------------------------------------
doc = Document()

# 默认样式
normal = doc.styles["Normal"]
set_style_font(normal, SONG, 12)
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.space_after = Pt(0)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

sec1 = doc.sections[0]
set_sect_margins(sec1)
# 封面内容垂直居中
vAlign = OxmlElement("w:vAlign")
vAlign.set(qn("w:val"), "center")
insert_sectpr_child(sec1._sectPr, vAlign)

# 封面不编页码：页脚为空
sec1.footer.is_linked_to_previous = False
for p in sec1.footer.paragraphs:
    p.text = ""

# 封面标题
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.line_spacing = 1.5
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
r = p.add_run(TITLE)
set_run(r, HEI, 22)  # 二号
# “段后 1 行”
spacing = p._p.pPr.find(qn("w:spacing"))
if spacing is None:
    spacing = OxmlElement("w:spacing")
    p._p.pPr.append(spacing)
spacing.set(qn("w:afterLines"), "100")
spacing.set(qn("w:after"), "0")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.line_spacing = 1.5
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
r = p.add_run(SUBTITLE)
set_run(r, HEI, 15)  # 小三

# 封面信息（空两行后，两字号居中块）
for _ in range(2):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("")
    set_run(r, SONG, 16)

for label, value in COVER:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(5.0)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(label + "：")
    set_run(r, HEI, 16)
    r = p.add_run(value)
    set_run(r, SONG, 16)

# ----------------------------------------------------------------------------
# 第二节：摘要 + 正文 + 参考文献（页码从 1 开始）
# ----------------------------------------------------------------------------
sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
set_sect_margins(sec2)
# add_section 会复制上一节的 sectPr，这里去掉封面的“垂直居中”，让正文从页顶开始
for v in sec2._sectPr.findall(qn("w:vAlign")):
    sec2._sectPr.remove(v)

# 页码：重新从 1 开始
pgNumType = OxmlElement("w:pgNumType")
pgNumType.set(qn("w:start"), "1")
insert_sectpr_child(sec2._sectPr, pgNumType)

# 页脚：底部居中页码
sec2.footer.is_linked_to_previous = False
fp = sec2.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fp.paragraph_format.space_before = Pt(0)
fp.paragraph_format.space_after = Pt(0)
fp.paragraph_format.line_spacing = 1.0
# 左 2.5cm、右 2cm 的页边距使版心中心比纸张中心偏右 0.25cm，这里用右缩进抵消，使页码对准页面中线
fp.paragraph_format.right_indent = Pt(14.2)
add_page_field(fp)

# 摘要
h1(doc, "摘　要", page_break=False, centered=True)

p = body_para(doc, ABSTRACT)

# 关键词
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.line_spacing = 1.5
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("关键词：")
set_run(r, HEI, 12)
r = p.add_run(KEYWORDS)
set_run(r, SONG, 12)

# 正文
first_h1 = True
for kind, text in BODY:
    if kind == "h1":
        h1(doc, text, page_break=first_h1)
        first_h1 = False
    elif kind == "h2":
        h2(doc, text)
    else:
        body_para(doc, text)

# 参考文献
h1(doc, "参考文献", page_break=False)
for i, ref in enumerate(REFERENCES, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Pt(0)
    r = p.add_run(f"[{i}] {ref}")
    set_run(r, SONG, 10.5)  # 五号

doc.save(OUT)

# ----------------------------------------------------------------------------
# 统计
# ----------------------------------------------------------------------------
def cjk_count(s):
    return len(re.findall(r"[\u4e00-\u9fff]", s))


def word_like(s):
    return cjk_count(s) + len(re.findall(r"[A-Za-z0-9]+", s))


body_text = "".join(t for k, t in BODY if k == "p")
print("saved:", OUT)
print("摘要 CJK:", cjk_count(ABSTRACT), "| 摘要 word-like:", word_like(ABSTRACT))
print("关键词:", len(KEYWORDS.split("；")))
print("正文 CJK:", cjk_count(body_text), "| 正文 word-like:", word_like(body_text))
concl = BODY[-1][1]
print("结论 CJK:", cjk_count(concl))
print("合计（摘要+正文）CJK:", cjk_count(ABSTRACT) + cjk_count(body_text),
      "| word-like:", word_like(ABSTRACT) + word_like(body_text))
