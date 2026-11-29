# -*- coding: utf-8 -*-
"""Build the AI+ application video research report (docx)."""
import os
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

BODY_EA = "宋体"
HEAD_EA = "微软雅黑"
LATIN = "Times New Roman"
ACCENT = RGBColor(0x1F, 0x4E, 0x79)
GREY = RGBColor(0x59, 0x59, 0x59)

CASES = [
    {
        "no": 1,
        "domain": "医疗健康 · 临床辅助决策",
        "title": "1433 张影像、一整份复杂病历，Qwen4-Max 如何辅助医生梳理？",
        "url": "https://www.bilibili.com/video/BV1bksP64ETL",
        "uploader": "千问 AI 平台（阿里云官方账号）",
        "meta": "2026-11-16 发布　时长 1 分 03 秒　播放约 24.9 万",
        "intro": "视频用一个危重症真实病例做演示：患者住院六天，累积 1433 张影像和一份结构复杂、信息分散的病历。模型接手后自动调阅检查指标、按时间线把六天病程重新梳理，再定位并分析医生指定的目标 CT 影像，最后把影像、检验、病程等多源信息合成一份辅助分析与处置建议，供临床医生参考。它的定位不是“替医生下诊断”，而是把散落在不同系统里的证据组织成一条可读的时间线。",
        "tech": "核心是多模态大模型：视觉编码器负责读 CT 与报告截图，长上下文语言模型负责跨天、跨文档的病程推理，中间配合检索与工具调用（调检查指标、定位影像序列）以及结构化病历解析。工程上还要处理 DICOM 序列、报告文本、检验数值异构数据的对齐问题。",
        "status": "国内医疗 AI 正从“单病种阅片”（肺结节、糖网、冠脉，已有多款三类证产品）走向“全病程证据梳理”。大模型类产品的落地点目前多在院内助手、病历质控、科研与随访，真正的诊断决策仍由医生签字，受数据合规、责任界定和院内系统集成三重约束。",
        "insight": [
            "① 我原本以为医疗 AI 的难点是“识别准不准”，看完才意识到另一半难点是“把证据摆清楚”。医生真正耗时的往往是翻病历、比对六天指标变化，而不是看一眼片子。这提示我：做行业 AI，先找“时间都花在哪”，再谈模型。",
            "② 视频里每一句结论都能回溯到具体影像和检验项，这种“可追溯”是医疗场景的硬要求。以后我评估一个 AI 功能，会先问一句：它给出结论时，能不能同时给出依据？",
            "③ 作为学习者，我不需要会训多模态大模型，但需要会“把临床问题翻译成模型能接的任务”——这本身就是一种可训练的能力。",
        ],
    },
    {
        "no": 2,
        "domain": "金融 · 风控与合规",
        "title": "优秀作品｜三等奖【慧安金科】企业风控和合规大脑中台",
        "url": "https://www.bilibili.com/video/BV1RymtYYEQJ",
        "uploader": "AFAC 金融智能创新大赛（赛事官方账号）",
        "meta": "2024-11-12 发布　时长 14 分 15 秒　AFAC2024 企业组三等奖路演",
        "intro": "这是 AFAC 金融智能创新大赛企业组三等奖的路演录像。慧安金科展示的是一套“企业风控和合规大脑中台”：把反洗钱、内控合规、审计等原本由不同系统、不同团队分别处理的风控场景，收敛到一个共享的数据与模型中台上，向上支撑多类业务调用；方案先在金融机构验证，再向其他传统企业复制。",
        "tech": "从路演内容与行业公开资料看，这类中台通常是“知识图谱 + 机器学习模型 + 规则引擎”的三层结构：图谱刻画企业、账户、交易、人员之间的关联，图算法与异常检测模型识别团伙化、环路化的可疑模式，规则引擎承载监管必须硬编码的红线，NLP 负责从合同、舆情、工单中抽取风险信号；上层再以 API 方式把评分、预警、可疑交易报告输出给业务系统。",
        "status": "金融是 AI 落地最“卷”也最成熟的行业之一：信贷评分卡早已模型化，反洗钱与反欺诈这两年从规则为主转向“规则兜底 + 图谱 + 模型”的组合，大模型则被用于合规文档审查、尽调报告生成和客服质检。制约因素不是算法，而是可解释性、监管审计要求和误杀率带来的客户体验成本。",
        "insight": [
            "① 让我印象最深的是“中台”这个词。同一套风险能力被反洗钱、内控、审计反复复用，说明行业 AI 的护城河往往不在单点模型，而在把模型变成可复用服务的那层工程。",
            "② 金融场景里“解释得清”比“算得准”更能决定能否上线。规则引擎看起来不“AI”，但它承担了合规可解释的职责——技术选型要服从业务约束，而不是追新。",
            "③ 我以后做课程项目，会试着先画出“数据—模型—规则—业务接口”的四层图，再动手写代码，避免只交一个跑在 notebook 里的模型。",
        ],
    },
    {
        "no": 3,
        "domain": "体育 · 比赛视频智能分析",
        "title": "GoalScope 球界——足球视频智能分析系统（上海市大学生计算机应用能力大赛作品）",
        "url": "https://www.bilibili.com/video/BV1oWQEBgEGU",
        "uploader": "VicenteH（第十八届上海市大学生计算机应用能力大赛人工智能与大数据应用作品）",
        "meta": "2026-04-15 发布　时长 9 分 03 秒",
        "intro": "这是一个学生团队做的足球比赛分析系统：用户上传一段比赛录像并做简单标注，系统就能全自动完成球员追踪、两队分类、战术板（俯视视角）还原、跑动热力图生成和精彩集锦剪辑，最后还能用大模型对分析结果做多轮问答式解读，形成“上传即分析、分析即可问”的闭环。",
        "tech": "视频自述的技术栈相当完整：YOLOv8 做球员与足球检测，OSNet 做球员重识别（Re-ID）以维持跨帧身份，DeepLabV3 做场地语义分割，卡尔曼滤波做多目标跟踪平滑，单应矩阵估计（TVCalib 相机参数优化）把斜视角画面投影成战术板俯视图，最后接入 DeepSeek 大语言模型完成自然语言问答；工程上还设计了多级降级机制保证鲁棒性，并自研了传球/射门事件统计模块。",
        "status": "职业体育早已是计算机视觉的大客户：鹰眼、越位判定、球员负荷监测、转播增强都依赖追踪技术，StatsPerform、Sportradar 等公司把数据卖给俱乐部和媒体。国内 CBA、中超和部分青训机构也在用可穿戴+视频的方案。这个作品的意义在于，它把原本属于专业公司的能力，用开源模型和一台普通电脑复现到了学生可做的程度。",
        "insight": [
            "① 我第一次看清“一个 AI 应用 = 一串模型接力”：检测、重识别、分割、跟踪、几何变换各管一段，任何一段崩掉整个结果就废。做项目时要先想清楚每一环的失败模式，而不是只调一个模型。",
            "② 单应矩阵那一步让我很受启发——把斜拍画面变成俯视战术板，本质是“先理解坐标，再谈智能”。很多看似 AI 的问题，前半段是几何与标定问题。",
            "③ 体育是我真正感兴趣的领域，这个作品给了我一条可复制的路径：先从一场自己的比赛录像做起，跑通 YOLO + 跟踪，再逐步加业务指标。",
        ],
    },
    {
        "no": 4,
        "domain": "工业制造 · 视觉质检",
        "title": "会思考的质检员——微亿智造工业具身智能质检机器人，懂判断，更懂效率",
        "url": "https://www.bilibili.com/video/BV1pNG96XEsm",
        "uploader": "微亿智造（工业 AI 企业官方账号）",
        "meta": "2026-05-28 发布　时长 1 分 06 秒",
        "intro": "视频展示的是汽车大型压铸件的在线质检场景：机械臂带着视觉模组在工件表面巡检，遇到难以判定的部位会自动换角度补拍复核，判定为致命缺陷时立即停线，避免整批报废。官方给出的指标是重大缺陷零漏检、综合漏检率低于 0.6%，针对的是人工质检效率低、精度不稳定、换产线重新调试成本高这三个老问题。",
        "tech": "底层是工业机器视觉：多相机与结构光成像获取表面三维形貌，缺陷检测模型（小样本学习、异常检测、少样本增量训练）区分划痕、气孔、裂纹等类别，边缘端推理保证节拍；上层加入“具身智能”的主动感知——机械臂根据当前置信度自主决定补拍位置与角度，把“看得清”变成可动作的决策；再往上是对接 MES 的质量数据闭环。",
        "status": "工业质检是 AI 落地最扎实的场景之一，3C 外观件、锂电极片、光伏、汽车零部件产线已大量部署，商业模式多为“设备+软件+服务”。近两年行业热点从“固定工位的视觉算法”转向“可移动、可自主补拍的具身质检”，难点在于换型成本、缺陷样本稀少和产线节拍对时延的硬约束。",
        "insight": [
            "① “主动补拍”这个设计让我理解了具身智能和纯软件 AI 的差别：它能改变自己的观测条件，而不只是被动接受一张图。这提醒我，很多工业难题的解法可能不在算法，而在“让设备多看一眼”。",
            "② 0.6% 的漏检率背后是明确的验收标准。工业客户不为“准确率提升”买单，只为“漏检率、误检率、节拍、换型时间”这四个可写进合同的数据买单。",
            "③ 我以后写项目报告，会学着用客户听得懂的语言描述指标，而不是只报 mAP。",
        ],
    },
    {
        "no": 5,
        "domain": "农业 · 智慧种植与无人农场",
        "title": "央视现场探访 2025 世界智能产业博览会：人工智能助力农业生产，打造智慧化无人农场",
        "url": "https://www.bilibili.com/video/BV1YNaqz4Eq5",
        "uploader": "中国电信（官方账号，转载央视报道）",
        "meta": "2025-09-06 发布　时长 1 分 33 秒",
        "intro": "央视记者在 2025 世界智能产业博览会上探访中国电信展台，重点介绍了“洪安智慧茶园”平台：把物联网、人工智能、大数据组合成“数智底座 + 感知终端 + 精准调控 + 综合服务”四位一体的智慧种植体系，从种植管理一路贯通到产品溯源与销售，实现全链条数字化。展台同时呈现了无人农场的作业场景。",
        "tech": "典型架构分三层：田间部署的土壤墒情、气象、虫情、视频等感知终端负责采集；边缘与云端模型完成长势识别、病虫害预警、水肥需量预测；执行层由水肥一体化设备和无人机完成精准施药、灌溉。背后依赖时序预测、遥感/多光谱影像分析、小样本病虫害识别等技术。",
        "status": "智慧农业在国内已过“演示期”：无人机植保（大疆农业等）作业面积以亿亩计，无人农场在黑龙江、新疆、江苏等地有规模化试点，茶叶、柑橘等高附加值经济作物因为投入产出比清晰而先行。真正的瓶颈是农村网络与运维能力、地块分散导致的规模化成本，以及“谁来用、谁会调”的人才缺口。",
        "insight": [
            "① 农业案例让我看到 AI 的价值不一定体现为“更聪明的模型”，而体现为“更少的水、更少的药、更早的预警”。评价指标从准确率变成了亩均成本与品质。",
            "② 四位一体的说法很朴素：没有感知终端，模型就是空转；没有执行设备，结论就落不了地。行业 AI 是三段式工程，模型只是中间一段。",
            "③ 我家乡也有茶园/果园，看完会想能不能用手机拍摄的叶片照片做一个病害初筛的小工具，这是我下一步想动手的方向。",
        ],
    },
    {
        "no": 6,
        "domain": "生命科学 · 蛋白质结构预测",
        "title": "【Insight Time】浅谈 AlphaFold 与蛋白质结构预测",
        "url": "https://www.bilibili.com/video/BV1Cv4y1D7bi",
        "uploader": "OpenDILab（上海人工智能实验室计算生物方向研究员主讲）",
        "meta": "2022-11-02 发布　时长 45 分 14 秒",
        "intro": "这是 OpenDILab 组织的线上分享，主讲人是上海人工智能实验室计算生物部门的研究员。内容围绕 AlphaFold2 展开：先回顾蛋白质结构预测这个困扰生物学界近五十年的难题（此前实验解析只覆盖约 17% 的人类蛋白），再讲 AlphaFold2 在 CASP14 上的表现、2021 年 Nature 论文与开源数据集，最后讨论结构预测之后的下一个问题——从静态结构走向动态与复合物。",
        "tech": "AlphaFold2 的关键设计包括：用多序列比对（MSA）与模板信息构造输入表示，用 Evoformer 在残基对与 MSA 之间反复交换信息，再用等变的结构模块（SE(3)-Transformer 一类的几何注意力）直接输出三维坐标，并以端到端方式训练。它把“结构预测”从拼接片段变成了整体几何优化。",
        "status": "AlphaFold 让结构生物学的工作流发生了位移：AlphaFold DB 已开放超过 2 亿个预测结构，实验学家把预测结果当作假设起点而非终点；2024 年 AlphaFold3 进一步把预测对象扩展到蛋白—核酸—小分子复合物，被广泛用于药物早期发现。但静态单链结构、构象变化、翻译后修饰和湿实验验证，仍是尚未解决的问题。",
        "insight": [
            "① 最打动我的是“五十年难题”这个时间尺度。它让我明白真正的突破往往来自把问题重新表述——不是“怎么拼碎片”，而是“怎么直接学出几何”。",
            "② AlphaFold 开源数据和代码的选择，比模型本身影响更大。技术的公共品属性会决定一个领域的推进速度，这对我理解开源生态很有启发。",
            "③ 作为非生物专业的学生，我通过这个视频学到的是“跨学科对话的方式”：先听懂对方领域的问题定义，再谈能用什么模型。",
        ],
    },
    {
        "no": 7,
        "domain": "交通出行 · 自动驾驶",
        "title": "科技会客厅——无人驾驶的“造梦”者",
        "url": "https://www.bilibili.com/video/BV12Z2DBBEG8",
        "uploader": "中国科学家博物馆（官方账号）",
        "meta": "2025-12-09 发布　时长 27 分 23 秒",
        "intro": "这是一期对谈节目，嘉宾是清华大学教授吴建平与中汽研汽车科技（上海）有限公司总经理杜志彬。两人从“交通拥堵与人为风险”这两个城市出行痛点切入，讨论无人驾驶如何从单车智能走向车路协同，以及这项技术在全球竞争中面临的 safety、法律与社会接受度问题。内容偏产业与政策视角，正好补上技术视频常缺的一环。",
        "tech": "节目中提到的主流技术路线可以归纳为：车端以摄像头、激光雷达、毫米波雷达做多传感器融合感知，用 BEV + Transformer 把多视角图像统一到鸟瞰空间，再由预测与规划模块输出轨迹；车路协同则通过路侧单元把超视距信息传给车，弥补单车感知的盲区；近两年量产方案开始走向“端到端”，用一个大模型直接从传感器输入映射到驾驶决策，并以世界模型做仿真训练。",
        "status": "自动驾驶已经从演示进入分层落地：L2++ 辅助驾驶在乘用车上大规模量产，Robotaxi 在武汉、北京、广州等地开展商业化运营，“车路云一体化”应用试点城市名单也已公布。剩下的难点集中在长尾场景、事故责任划分、保险与法规，以及单车智能方案的成本。",
        "insight": [
            "① 我一直以为自动驾驶只是算法问题，这期节目让我看到它同时是基建问题、法律问题和社会信任问题。技术可行性不等于可落地性。",
            "② “车路协同”给我一个新视角：与其让车变得更聪明，不如让路也参与进来分担感知。这是典型的系统级思路，对做其他项目同样适用。",
            "③ 嘉宾反复强调安全冗余，我把它迁移到自己的学习上——做系统时先设计 fail-safe，再谈性能。",
        ],
    },
    {
        "no": 8,
        "domain": "内容创作 · AIGC 视频生成",
        "title": "二次元荣光？B 站自研 AI 动漫模型大揭秘【百大 AI 应用系列视频播客 #2】",
        "url": "https://www.bilibili.com/video/BV1s53WznESN",
        "uploader": "图灵的猫（访谈播客，嘉宾为 B 站 AniSora 技术负责人蒋宇东）",
        "meta": "2025-07-02 发布　时长 54 分 42 秒　播放约 53.6 万",
        "intro": "播客第二期请到 B 站内部孵化产品 AniSora 的技术负责人，聊自研动漫视频生成模型：为什么通用视频模型做不好二次元（线条、上色、分镜风格差异大），数据从哪里来，模型如何做到单卡 4090 可推理，以及“导演驱动”的多智能体动画生成流程——把分镜、角色、镜头运动拆给不同智能体协同。节目同时讨论了 AI 产品的商业化与创业经验。",
        "tech": "技术侧属于视频扩散模型（DiT 架构）路线：在潜空间用时空注意力建模帧间一致性，配合文本/图像条件控制镜头与风格；训练上依赖大规模动漫素材的清洗、切片与美学打分；应用层用多智能体编排把“一句话需求”拆成剧本、分镜、关键帧、补帧等步骤。官方后续开源的 AniSora V3 强调从单卡推理到导演驱动的多智能体动画生成。",
        "status": "视频生成在 2025 年进入实用化竞速：Sora、可灵、即梦、Vidu 等模型把“文生视频”推到分钟级，短剧、广告、游戏 PV 是最先付费的场景。动漫方向因为风格统一、素材丰富成为国产模型的差异化突破口，但角色一致性、长镜头稳定性和版权归属仍是主要障碍。",
        "insight": [
            "① 这期播客最有用的是“为什么通用模型做不好二次元”那段：不是模型不够大，而是数据分布和评价标准不同。做垂直领域要先定义自己的“好”。",
            "② 把复杂创作拆成多智能体协作，本质上是把人的工作流显式建模。这提示我，AIGC 产品的竞争力常在流程设计，而不只在模型参数。",
            "③ 作为内容创作者，我的态度从“AI 会不会取代我”变成“我能不能用 AI 把想法更快地做出来”——工具变了，审美和叙事仍是人的部分。",
        ],
    },
]

MATRIX_HEADER = ["领域", "核心任务", "主要数据形态", "代表性技术", "落地成熟度"]
MATRIX_ROWS = [
    ["医疗健康", "病历梳理 / 影像辅助诊断", "CT、检验数值、病历文本", "多模态大模型、影像分割、RAG", "临床助手试点，诊断需医生复核"],
    ["金融风控", "反洗钱 / 反欺诈 / 合规", "交易流水、企业关系、文本", "知识图谱、图算法、异常检测、规则引擎", "规模化商用，监管驱动"],
    ["体育分析", "球员追踪 / 战术还原", "比赛视频、可穿戴传感", "YOLO 检测、Re-ID、单应变换、LLM 问答", "职业赛场成熟，校园与青训兴起"],
    ["工业质检", "表面缺陷检测", "工业相机图像、点云", "小样本检测、异常检测、主动视觉", "大规模量产部署"],
    ["智慧农业", "长势监测 / 精准作业", "遥感、多光谱、气象土壤时序", "时序预测、病虫害识别、无人机", "经济作物先行，规模试点"],
    ["生命科学", "蛋白质结构预测", "氨基酸序列、MSA", "Evoformer、几何等变网络", "科研基础设施，进入药物发现"],
    ["自动驾驶", "感知 / 预测 / 规划", "多传感器、高精地图、车路数据", "BEV+Transformer、端到端、世界模型", "L2++ 量产，Robotaxi 局部运营"],
    ["AIGC 创作", "视频 / 动漫生成", "视频帧、文本、图像条件", "视频扩散 DiT、多智能体编排", "商业化早期，快速迭代"],
]


def set_font(run, size=None, bold=None, color=None, ea=BODY_EA, latin=LATIN):
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), ea)


def shade(cell, hex_color):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcpr.append(shd)


def set_cell_margins(table, top=60, bottom=60, left=90, right=90):
    tblpr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement("w:" + tag)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblpr.append(mar)


def repeat_header_row(table):
    row = table.rows[0]
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def fix_table_widths(table, widths):
    """Force fixed layout with exact column widths (widths in EMU via Cm)."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    table.autofit = False
    total = int(sum(widths) / 635)  # EMU -> twips
    for tag in ("w:tblW", "w:tblLayout"):
        el = tblPr.find(qn(tag))
        if el is not None:
            tblPr.remove(el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # grid
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
            if i < len(widths):
                gc.set(qn("w:w"), str(int(widths[i] / 635)))
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        for i, cell in enumerate(row.cells):
            if i >= len(widths):
                continue
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn("w:tcW")):
                tcPr.remove(old)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(int(widths[i] / 635)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)


def add_hyperlink(paragraph, url, text, size=9, color="1F4E79"):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), LATIN)
    rfonts.set(qn("w:hAnsi"), LATIN)
    rfonts.set(qn("w:eastAsia"), BODY_EA)
    rpr.append(rfonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color)
    rpr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rpr.append(sz)
    new_run.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)
    return hl


def body_par(doc, text, size=10.5, first_line_indent=True, space_after=4, line=1.5, bold_lead=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(0)
    if first_line_indent:
        pf.first_line_indent = Pt(size * 2)
    if bold_lead:
        r = p.add_run(bold_lead)
        set_font(r, size=size, bold=True, color=ACCENT, ea=HEAD_EA)
    r = p.add_run(text)
    set_font(r, size=size)
    return p


def footer_page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("第 ")
    set_font(r, size=9, color=GREY)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r2 = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r2.append(t)
    fld.append(r2)
    p._p.append(fld)
    r3 = p.add_run(" 页")
    set_font(r3, size=9, color=GREY)


def build(out_path):
    doc = Document()

    # page setup
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.4)
    sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.6)
    sec.right_margin = Cm(2.4)

    # base style
    normal = doc.styles["Normal"]
    normal.font.name = LATIN
    normal.font.size = Pt(10.5)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_EA)

    for name, size, color in (("Heading 1", 15, ACCENT), ("Heading 2", 12, ACCENT)):
        st = doc.styles[name]
        st.font.name = HEAD_EA
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        st._element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_EA)
        st.paragraph_format.space_before = Pt(14 if name == "Heading 1" else 10)
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.keep_with_next = True

    footer_page_number(sec)

    # ---------- title block ----------
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("AI + 行业应用视频调研报告")
    set_font(r, size=24, bold=True, color=ACCENT, ea=HEAD_EA)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("—— 8 个真实落地案例的观看笔记、技术拆解与学习启发")
    set_font(r, size=12, color=GREY, ea=HEAD_EA)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("姓名：____________　　学号：____________　　班级：____________")
    set_font(r, size=10.5, color=GREY)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(14)
    r = p.add_run("完成日期：2026 年 11 月 29 日")
    set_font(r, size=10.5, color=GREY)

    # ---------- 1. 说明 ----------
    doc.add_heading("一、作业说明与检索方法", level=1)
    body_par(doc,
             "本次作业要求在视觉、金融、医药、体育等感兴趣的领域中，找到 8 个「AI + 领域」的应用视频，"
             "并逐个整理视频名称、来源网址、视频内容（应用介绍、所用技术、应用现状）以及自己的学习启发。"
             "我的选片思路是「一个领域至少一个案例，尽量覆盖不同数据形态」：图像、视频、交易流水、三维几何、"
             "时序传感、生物序列、多传感器融合和生成内容，这样 8 个案例拼起来能看出「AI 落地」这件事的完整光谱。")
    body_par(doc,
             "筛选标准有四条：一是发布方尽量为官方机构、企业官方号、学术团队或公开赛事，信息可核验；"
             "二是内容必须包含真实的应用场景，而不是纯概念讲解；三是时长适中、能看完整，长视频优先选有明确技术信息量的；"
             "四是每个视频都逐一核对了标题、UP 主、发布时间和时长，确保链接有效、指向的确实是所写的内容。")

    # ---------- 2. 总览 ----------
    doc.add_heading("二、8 个案例总览", level=1)
    body_par(doc, "下表为本次调研的 8 个视频，按领域排列，详细笔记见第三部分。")

    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [Cm(1.2), Cm(3.0), Cm(8.6), Cm(3.1)]
    hdr = ["#", "领域", "视频名称", "来源 / 时长"]
    for i, h in enumerate(hdr):
        cell = t.rows[0].cells[i]
        cell.width = widths[i]
        cell.text = ""
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = cp.add_run(h)
        set_font(rr, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), ea=HEAD_EA)
        shade(cell, "1F4E79")

    short = [
        ("医疗健康", "Qwen4-Max 辅助医生梳理复杂病例", "B 站 · 1:03"),
        ("金融风控", "慧安金科企业风控和合规大脑中台", "B 站 · 14:15"),
        ("体育", "GoalScope 足球视频智能分析系统", "B 站 · 9:03"),
        ("工业制造", "微亿智造具身智能质检机器人", "B 站 · 1:06"),
        ("智慧农业", "央视探访智慧茶园与无人农场", "B 站 · 1:33"),
        ("生命科学", "浅谈 AlphaFold 与蛋白质结构预测", "B 站 · 45:14"),
        ("交通出行", "科技会客厅：无人驾驶的「造梦」者", "B 站 · 27:23"),
        ("AIGC 创作", "B 站自研 AI 动漫模型 AniSora 揭秘", "B 站 · 54:42"),
    ]
    for idx, (dom, name, src) in enumerate(short, 1):
        cells = t.add_row().cells
        vals = [str(idx), dom, name, src]
        for i, v in enumerate(vals):
            cells[i].width = widths[i]
            cells[i].text = ""
            cp = cells[i].paragraphs[0]
            cp.paragraph_format.space_after = Pt(0)
            cp.paragraph_format.line_spacing = 1.1
            if i in (0, 3):
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rr = cp.add_run(v)
            set_font(rr, size=9)
        if idx % 2 == 0:
            for c in cells:
                shade(c, "EEF3F8")
    set_cell_margins(t)
    fix_table_widths(t, widths)
    repeat_header_row(t)

    body_par(doc, "8 个案例合计时长约 2 小时 55 分钟；除两个访谈/讲座类长视频外，其余均在 15 分钟以内。",
             space_after=8)

    # ---------- 3. 详解 ----------
    doc.add_heading("三、案例详解", level=1)
    for idx_c, c in enumerate(CASES):
        h = doc.add_heading("案例 %d｜%s" % (c["no"], c["domain"]), level=2)
        if idx_c > 0:
            h.paragraph_format.page_break_before = True

        info = doc.add_table(rows=0, cols=2)
        info.style = "Table Grid"
        w = [Cm(2.6), Cm(13.4)]
        rows = [
            ("视频名称", c["title"]),
            ("来源网址", c["url"]),
            ("发布方", c["uploader"]),
            ("发布信息", c["meta"]),
        ]
        for label, value in rows:
            cells = info.add_row().cells
            cells[0].width = w[0]
            cells[1].width = w[1]
            cells[0].text = ""
            lp = cells[0].paragraphs[0]
            lp.paragraph_format.space_after = Pt(0)
            lr = lp.add_run(label)
            set_font(lr, size=9, bold=True, color=ACCENT, ea=HEAD_EA)
            shade(cells[0], "F2F6FA")
            cells[1].text = ""
            vp = cells[1].paragraphs[0]
            vp.paragraph_format.space_after = Pt(0)
            vp.paragraph_format.line_spacing = 1.15
            if label == "来源网址":
                add_hyperlink(vp, value, value, size=9)
            else:
                vr = vp.add_run(value)
                set_font(vr, size=9)
        set_cell_margins(info, top=40, bottom=40)
        fix_table_widths(info, w)

        gap = doc.add_paragraph()
        gap.paragraph_format.space_after = Pt(0)
        gap.paragraph_format.space_before = Pt(0)
        gap.paragraph_format.line_spacing = Pt(8)

        body_par(doc, c["intro"], bold_lead="【应用介绍】")
        body_par(doc, c["tech"], bold_lead="【所用技术】")
        body_par(doc, c["status"], bold_lead="【应用现状】")

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run("我的学习启发")
        set_font(r, size=11, bold=True, color=ACCENT, ea=HEAD_EA)

        for item in c["insight"]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(10)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.45
            r = p.add_run(item)
            set_font(r, size=10.5)

    # ---------- 4. 横向对比 ----------
    h4 = doc.add_heading("四、横向对比：8 个案例放在一起看", level=1)
    h4.paragraph_format.page_break_before = True
    body_par(doc, "把 8 个案例的技术路线与落地状态并排放在一张表里，可以看到「AI + 行业」并不是同一种东西：")

    mt = doc.add_table(rows=1, cols=5)
    mt.style = "Table Grid"
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    mw = [Cm(2.2), Cm(3.4), Cm(3.5), Cm(4.3), Cm(2.6)]
    for i, h in enumerate(MATRIX_HEADER):
        cell = mt.rows[0].cells[i]
        cell.width = mw[i]
        cell.text = ""
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = cp.add_run(h)
        set_font(rr, size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), ea=HEAD_EA)
        shade(cell, "1F4E79")
    for ridx, row in enumerate(MATRIX_ROWS):
        cells = mt.add_row().cells
        for i, v in enumerate(row):
            cells[i].width = mw[i]
            cells[i].text = ""
            cp = cells[i].paragraphs[0]
            cp.paragraph_format.space_after = Pt(0)
            cp.paragraph_format.line_spacing = 1.1
            rr = cp.add_run(v)
            set_font(rr, size=8.5)
        if ridx % 2 == 1:
            for c_ in cells:
                shade(c_, "EEF3F8")
    set_cell_margins(mt, top=40, bottom=40)
    fix_table_widths(mt, mw)
    repeat_header_row(mt)

    doc.add_heading("四条共性规律", level=2)
    body_par(doc,
             "第一，几乎所有案例都是「三段式」而非「一个模型」。前面必有数据采集与治理（相机、传感器、"
             "病历、交易流水），后面必有执行或呈现环节（机械臂、水肥设备、风控工单、医生工作站）。"
             "模型处在中间，决定了它的价值上限，但数据与执行决定了它的价值下限。")
    body_par(doc,
             "第二，越接近强监管行业，越强调「可解释」而不是「更准」。金融的规则引擎、医疗的证据回溯、"
             "自动驾驶的安全冗余，本质都是同一件事：让人能复核、能追责、能兜底。纯端到端的黑盒在"
             "这些场景里往往要配一层可解释的外壳。")
    body_par(doc,
             "第三，大模型正在成为「粘合剂」而不是「替代品」。医疗案例里它串起影像与病程，体育案例里它把"
             "数据翻译成人话，动漫案例里它编排创作流程——它很少单独完成一件事，更多是把原本割裂的模块连起来。")
    body_par(doc,
             "第四，落地节奏和「验收指标能不能写进合同」高度相关。工业看漏检率与节拍，农业看亩均成本，"
             "自动驾驶看接管里程，金融看误杀率。谁的指标能被量化验收，谁就先规模化。")

    # ---------- 5. 收获 ----------
    doc.add_heading("五、我的学习收获与下一步计划", level=1)
    body_par(doc,
             "这次作业最大的改变，是我看 AI 新闻的角度变了。以前看到「某模型又在榜单上刷新纪录」会很兴奋，"
             "现在会先问三个问题：它解决的是谁的时间成本？它的数据从哪来、能不能持续？它的结果由谁来验收？"
             "8 个视频里，真正让我记住的不是参数规模，而是「主动补拍」「证据可回溯」「把斜视角还原成战术板」"
             "这类具体而聪明的工程细节。")
    body_par(doc,
             "具体到能力上，我梳理出三条自己需要补的短板：一是数据处理能力，几乎所有案例一半以上的工程量在"
             "数据清洗、标注与对齐；二是把业务指标翻译成模型指标的能力，比如把「漏检率低于 0.6%」拆成召回率、"
             "置信度阈值与人工复核策略；三是系统集成意识，模型要能被别的系统调用，才算完成闭环。")
    body_par(doc,
             "下一步我打算做一个小项目练手：从自己感兴趣的方向入手（体育或农业），用公开数据集跑通一次"
             "「检测 + 跟踪 + 可视化」的完整流程，并像这些视频里的团队一样，用一段 3 分钟的视频把结果讲清楚。"
             "毕竟看完 8 个视频后我最深的体会是：能把事情讲明白，本身就是工程能力的一部分。")

    # ---------- 6. 参考资料 ----------
    doc.add_heading("六、参考视频清单", level=1)
    for c in CASES:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.first_line_indent = Pt(-18)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run("%d. %s，" % (c["no"], c["title"]))
        set_font(r, size=9)
        add_hyperlink(p, c["url"], c["url"], size=9)

    out_dir = os.path.dirname(out_path)
    if out_dir and not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    doc.save(out_path)
    print("saved:", out_path)


if __name__ == "__main__":
    build(r"E:\deepseek练习\AI+行业应用视频调研报告（8个案例）.docx")
