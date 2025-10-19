# -*- coding: utf-8 -*-
from datetime import date
from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import os


def add_field(paragraph, field_text):
    run = paragraph.add_run()
    fld_char_begin = OxmlElement('w:fldChar')
    fld_char_begin.set(qn('w:fldCharType'), 'begin')

    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = field_text

    fld_char_separate = OxmlElement('w:fldChar')
    fld_char_separate.set(qn('w:fldCharType'), 'separate')

    fld_char_end = OxmlElement('w:fldChar')
    fld_char_end.set(qn('w:fldCharType'), 'end')

    r = run._r
    r.append(fld_char_begin)
    r.append(instr_text)
    r.append(fld_char_separate)
    r.append(fld_char_end)


def add_toc(document):
    # Insert a TOC field: TOC \o "1-3" \h \z \u
    p = document.add_paragraph()
    add_field(p, 'TOC \\o "1-3" \\h \\z \\u')


def set_page_number_restart(section, start_at=1):
    sectPr = section._sectPr
    pgNumType = OxmlElement('w:pgNumType')
    pgNumType.set(qn('w:start'), str(start_at))
    sectPr.append(pgNumType)


def set_footer_page_number_center(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    if not footer.paragraphs:
        p = footer.add_paragraph()
    else:
        p = footer.paragraphs[0]
        # clear any text
        if p.text:
            for run in p.runs:
                run.clear()
            p.text = ''
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_field(p, 'PAGE')


def add_heading1(document, text):
    p = document.add_paragraph(text, style='Heading 1')
    p.paragraph_format.page_break_before = True
    return p


def add_heading2(document, text):
    return document.add_paragraph(text, style='Heading 2')


def add_heading3(document, text):
    return document.add_paragraph(text, style='Heading 3')


def add_list(document, text, level=1):
    style = 'List Bullet' if level == 1 else f'List Bullet {level}'
    return document.add_paragraph(text, style=style)


def build_document(output_path):
    document = Document()

    # Global paragraph formatting
    normal = document.styles['Normal']
    pf = normal.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)

    # Cover page
    title = document.add_paragraph('人脸识别在生活中的应用', style='Title')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = document.add_paragraph('计划书', style='Subtitle')
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    today_str = date.today().isoformat()
    date_p = document.add_paragraph(today_str)
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # New section for body content (start page numbering here)
    body_section = document.add_section(WD_SECTION_START.NEW_PAGE)

    # Empty header, centered footer with page number starting at 1
    header = body_section.header
    header.is_linked_to_previous = False
    # Ensure header is empty
    if header.paragraphs:
        for para in header.paragraphs:
            if para.text:
                for run in para.runs:
                    run.clear()
                para.text = ''

    set_page_number_restart(body_section, 1)
    set_footer_page_number_center(body_section)

    # TOC
    add_toc(document)

    # Content
    add_heading1(document, '1 项目概述')
    add_list(document, '项目名称：人脸识别在生活中的应用')
    add_list(document, '项目目标：在合规与隐私保护前提下，构建低延迟、高准确、可规模化的人脸识别能力，支持安防门禁、无感支付、智慧出行、智能零售等多场景落地。')
    add_list(document, '预期收益：')
    add_list(document, '提升体验：通行/支付“秒级”完成，减少排队与接触', level=2)
    add_list(document, '提升效率：降低人力核验成本，自动化稽核', level=2)
    add_list(document, '风险控制：结合活体与风控策略，降低冒用与欺诈', level=2)
    add_list(document, '成功标准（高层指标）：')
    add_list(document, '1:1 验证 FAR ≤ 0.1%，FRR ≤ 2%，P99 延迟 ≤ 300ms（端侧）；≤ 600ms（云侧）', level=2)
    add_list(document, '1:N 检索（N≤10k）Top-1 ≥ 97%，P99 延迟 ≤ 500ms（混合架构）', level=2)
    add_list(document, '隐私合规模块全覆盖：告知-同意可追溯、可撤回、数据最小化、访问控制、加密存储', level=2)

    add_heading1(document, '2 背景与趋势')
    add_list(document, '行业趋势：传感器成本下降、终端算力提升、边云协同成熟；监管趋严（个人信息保护/人脸数据敏感性强化）')
    add_list(document, '典型痛点：误识/拒识带来的体验风险；跨场景域泛化能力不足；隐私合规与公众舆论风险高')

    add_heading1(document, '3 利益相关方与职责')
    add_list(document, '业务部门：提出场景与目标、评估 ROI')
    add_list(document, '法务与合规：审查合规、拟定告知与同意文案、审计机制')
    add_list(document, '数据与算法：数据治理、模型训练/评估/上线')
    add_list(document, '平台与架构：端云选型、服务编排、可观测性与弹性')
    add_list(document, '安全：密钥、加密、渗透与红队、隐私计算方案')
    add_list(document, '运营：SOP、客服与应急预案、AB 实验')

    add_heading1(document, '4 核心应用场景与需求要点')

    add_heading2(document, '4.1 门禁与考勤（园区/楼宇/校园）')
    add_list(document, '需求：离线可用、0.5–1m 距离内0.3s开门、活体检测、弱光可用')
    add_list(document, 'KPI：验证 FAR ≤ 0.1%，FRR ≤ 2%，P99 ≤ 300ms')
    add_list(document, '合规：现场显著告知+选择替代通道（IC卡/二维码），数据最小化与本地化优先')

    add_heading2(document, '4.2 无感支付（餐饮/自助售卖）')
    add_list(document, '需求：与支付系统对接、二次确认（金额/阈值）、风险分级')
    add_list(document, 'KPI：1:1 验证 P99 ≤ 400ms，纠纷率 ≤ 千分之1')
    add_list(document, '合规：明示同意、撤回/删除通道、交易留痕与风控审计')

    add_heading2(document, '4.3 智能零售（会员识别/客流分析）')
    add_list(document, '需求：同意后启用会员识别；群体统计仅输出非识别化指标')
    add_list(document, 'KPI：识别 Top-1 ≥ 97%（已注册会员），客流统计误差 ≤ 5%')
    add_list(document, '合规：会员识别与客流分析分离处理，去标识化输出')

    add_heading2(document, '4.4 智慧出行（站点闸机/停车场）')
    add_list(document, '需求：通行高并发、与票务/车牌融合、脱网兜底')
    add_list(document, 'KPI：单通道≥30人/分钟，P99 ≤ 300ms')
    add_list(document, '合规：最短保存期限、用途受限、异常事件审计')

    add_heading2(document, '4.5 医疗/政务大厅（实名核验）')
    add_list(document, '需求：与二代证/实人认证平台对接，弱网容错')
    add_list(document, 'KPI：验证准确率 ≥ 99%，P99 ≤ 600ms')
    add_list(document, '合规：高强度加密、专用网络、严格访问控制与审计')

    add_heading1(document, '5 技术方案总览')
    add_list(document, '功能模块：')
    add_list(document, '采集与前处理：人脸检测、关键点定位、质量评估、光照/模糊筛选', level=2)
    add_list(document, '活体检测：RGB+IR/Depth 多模态优先；无活体得分拒绝', level=2)
    add_list(document, '特征提取与向量化：基于深度模型（ArcFace/InsightFace 等）', level=2)
    add_list(document, '1:1 验证与 1:N 检索：Faiss/Annoy/HNSW 向量检索', level=2)
    add_list(document, '人脸库管理：加密存储、分库分权、过期清理与回收站', level=2)
    add_list(document, '业务编排与风控：阈值策略、二次确认、多因子融合（人脸+PIN/卡）', level=2)
    add_list(document, '运维与监控：QPS、延迟、准确率、模型漂移、审计日志', level=2)

    add_list(document, '端/云/混合架构选型：')
    add_list(document, '端侧优先：门禁、弱网、低时延需求强', level=2)
    add_list(document, '云侧优先：多点集中管理、与支付/证件核验对接', level=2)
    add_list(document, '混合：端侧完成人脸质量与特征提取，云侧完成检索与风控', level=2)

    add_list(document, '关键技术指标：')
    add_list(document, '延迟预算：采集≤80ms、前处理≤60ms、特征≤80ms、检索≤100–200ms', level=2)
    add_list(document, '可靠性：服务可用性 ≥ 99.9%，灰度/回滚<5分钟', level=2)
    add_list(document, '兼容性：支持多摄像头与主流边缘盒子（ARM/x86/NPU）', level=2)

    add_heading1(document, '6 数据与模型')
    add_list(document, '数据策略：')
    add_list(document, '数据最小化：仅保存必要向量、脱敏存储；默认不保留原始图像', level=2)
    add_list(document, '域覆盖：室内/室外、强/弱光、遮挡、年龄/性别/肤色多样性', level=2)
    add_list(document, '标注治理：双人复核与一致性评估；难例库单独管理', level=2)

    add_list(document, '模型选择与训练：')
    add_list(document, '基线：ResNet/IR-SE + ArcFace 损失；蒸馏得到轻量化端侧模型', level=2)
    add_list(document, '活体：多模态融合或视频时序策略，抗重放/面具攻击', level=2)
    add_list(document, '优化：量化/裁剪/编译器优化（TensorRT、OpenVINO、CoreML）', level=2)

    add_list(document, '评估指标：')
    add_list(document, 'ROC/DET 曲线、TPR@FAR=1e-4、Top-1@N、EER、AUC', level=2)
    add_list(document, '端侧 FPS、功耗与温升', level=2)
    add_list(document, '公平性：不同人群分层指标差异 ≤ 2–3pp', level=2)

    add_heading1(document, '7 安全、隐私与合规')
    add_list(document, '法律框架：依据适用地区的个人信息保护法规（如中国《个保法》、欧盟 GDPR、CCPA 等）')
    add_list(document, '合规实践：')
    add_list(document, '明示告知与可撤回同意；始终提供非人脸替代方案', level=2)
    add_list(document, '目的限定、最小必要、最短保存、定期脱敏/删除', level=2)
    add_list(document, '数据主体权利：查询、更正、删除、导出、申诉通道', level=2)
    add_list(document, '安全控制：')
    add_list(document, '端到端加密（传输TLS1.2+，存储AES-256/GCM），密钥托管与轮换', level=2)
    add_list(document, '零信任访问、细粒度 RBAC、双人审批操作、全量审计', level=2)
    add_list(document, '对抗样本与重放防护，设备指纹与防篡改', level=2)
    add_list(document, '人脸库治理：')
    add_list(document, '分环境/分业务隔离；白盒审计；批量脱敏与到期清理', level=2)
    add_list(document, '第三方安全评估与渗透测试', level=2)

    add_heading1(document, '8 体验与交互设计')
    add_list(document, '流程：进入可识别区—摄取—活体通过—识别/验证—结果反馈—异常兜底')
    add_list(document, '兜底：失败≥2次自动转人工或改用二维码/卡；金额异常触发输入PIN')
    add_list(document, '隐私提示：显著标识与可停用；提供一键删除记录与退出机制')
    add_list(document, '无障碍：语音播报、触感反馈、视线引导框')

    add_heading1(document, '9 系统架构与接口')
    add_list(document, '参考架构：')
    add_list(document, '采集端（IPC/门禁一体机/移动端）→ 边缘推理（SDK/容器）→ 云侧服务（网关、特征库、检索、风控、审计）→ 业务系统（门禁/支付/票务）', level=2)
    add_list(document, '关键接口（示例）：')
    add_list(document, '/detect, /liveness, /extract, /enroll, /verify(1:1), /identify(1:N), /revoke, /purge', level=2)
    add_list(document, '审计与治理：/consent, /export, /delete, /policy', level=2)
    add_list(document, '可观测性：')
    add_list(document, '指标：QPS、P50/P95/P99、TPR/FPR、活体通过率、模型漂移指数', level=2)
    add_list(document, '日志与追踪：分布式追踪、审计不可抵赖（时间戳+签名）', level=2)

    add_heading1(document, '10 实施路线与里程碑（示例 24 周）')
    add_list(document, '0–2 周：需求确认与合规评审，试点场景与KPI冻结')
    add_list(document, '3–6 周：POC（设备选型、基线模型、活体方案、端云链路）')
    add_list(document, '7–10 周：小规模试点（1–2 个点位/门店），A/B 与阈值优化')
    add_list(document, '11–16 周：规模化改造（向量库分片、弹性、可观测性完善）')
    add_list(document, '17–20 周：安全与合规审计、红队测试、应急演练')
    add_list(document, '21–24 周：全量上线与运营SOP、客服培训、季度复盘')

    add_heading1(document, '11 成本与预算（粗略框架）')
    add_list(document, '硬件：摄像头/补光/边缘盒/NPU/门禁一体机')
    add_list(document, '云资源：计算/存储/向量检索集群/带宽/CDN')
    add_list(document, '软件与研发：算法工程、平台与前后端、测试')
    add_list(document, '合规与安全：法务审计、渗透/红队、隐私影响评估（DPIA）')
    add_list(document, '运维与运营：监控告警、客服与培训、备件与保修')
    add_list(document, 'ROI 评估：人力节省、通行效率提升、转化提升、损失率下降')

    add_heading1(document, '12 风险与应对')
    add_list(document, '技术：极端光照/遮挡/口罩—多模态与红外；域外泛化—增量微调与难例库')
    add_list(document, '合规：同意管理与用途扩张—策略引擎与审计阻断')
    add_list(document, '舆情：用户反感—强制提供替代路径与数据透明')
    add_list(document, '运营：高峰拥堵—弹性扩容与边侧直通；断网—本地缓存与重试')

    add_heading1(document, '13 验收与KPI')
    add_list(document, '功能：全链路通过率 ≥ 99%')
    add_list(document, '性能：端侧 P99 ≤ 300ms，云侧 P99 ≤ 600ms')
    add_list(document, '准确：TPR@FAR=1e-4 ≥ 98%（按场景口径）')
    add_list(document, '合规：0 高风险项，重大问题整改闭环 ≤ 2 周')
    add_list(document, '体验：满意度 ≥ 90%，纠纷率 ≤ 千分之1')

    add_heading1(document, '14 运维与持续优化')
    add_list(document, '模型与阈值定期复盘（按季），上线前后对照测试')
    add_list(document, '模型漂移监测与自动告警，难例回灌训练')
    add_list(document, '漏斗与热力图分析，持续优化交互与视角引导')
    add_list(document, '版本管理：蓝绿/金丝雀发布、快速回滚')

    add_heading1(document, '15 后续规划')
    add_list(document, '多模态融合（人脸+声纹/指静脉）以提升安全')
    add_list(document, '隐私技术：联邦学习/同态/安全多方计算在跨域协同中的探索')
    add_list(document, '端侧 AI 芯片适配与更低功耗方案')
    add_list(document, '国际化合规模板与多地区数据驻留策略')

    # Ensure output directory exists
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    document.save(output_path)


if __name__ == '__main__':
    output = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'docs', '人脸识别在生活中的应用-计划书.docx')
    build_document(output)
