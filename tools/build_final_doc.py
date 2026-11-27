from __future__ import annotations

from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "色·坛城_最终文稿.docx"
IMG_DIR = ROOT / "output" / "extracted_images"
SRC_WORK = Path("/Users/imdea/Desktop/工作進行中/艺术治疗-0622交/色·坛城_作品自述与实施方案.docx")


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(table, top=80, start=120, bottom=80, end=120) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    if tbl_cell_mar is None:
        tbl_cell_mar = OxmlElement("w:tblCellMar")
        tbl_pr.append(tbl_cell_mar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tbl_cell_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tbl_cell_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, width_dxa=9360, indent_dxa=120) -> None:
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(width_dxa))
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_ind.set(qn("w:w"), str(indent_dxa))
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_cell_margins(table)


def set_col_widths(table, widths_dxa: list[int]) -> None:
    grid = table._tbl.tblGrid
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        table._tbl.insert(0, grid)
    for child in list(grid):
        grid.remove(child)
    for w in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(w))
        grid.append(col)
    for row in table.rows:
        for cell, w in zip(row.cells, widths_dxa):
            cell.width = Inches(w / 1440)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:type"), "dxa")
            tc_w.set(qn("w:w"), str(w))


def set_run_font(run, east_asia="宋体", latin="Calibri", size=None, bold=None, color=None) -> None:
    run.font.name = latin
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def configure_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)
    pf = normal.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.333
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for name, size, color, before, after in [
        ("Heading 1", 16, "2E74B5", 18, 10),
        ("Heading 2", 13, "2E74B5", 12, 6),
        ("Heading 3", 12, "1F4D78", 8, 4),
    ]:
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.208
        style.paragraph_format.keep_with_next = True

    caption = styles.add_style("CaptionCN", 1)
    caption.font.name = "Calibri"
    caption._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    caption.font.size = Pt(9)
    caption.font.color.rgb = RGBColor.from_string("555555")
    caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_before = Pt(4)
    caption.paragraph_format.space_after = Pt(8)
    caption.paragraph_format.line_spacing = 1.15

    quote = styles.add_style("LeadCN", 1)
    quote.font.name = "Calibri"
    quote._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    quote.font.size = Pt(11)
    quote.font.italic = True
    quote.font.color.rgb = RGBColor.from_string("1F4D78")
    quote.paragraph_format.left_indent = Inches(0.25)
    quote.paragraph_format.right_indent = Inches(0.2)
    quote.paragraph_format.space_before = Pt(6)
    quote.paragraph_format.space_after = Pt(10)
    quote.paragraph_format.line_spacing = 1.25


def add_p(doc: Document, text: str = "", style: str | None = None, align=None):
    p = doc.add_paragraph(style=style)
    if text:
        run = p.add_run(text)
        set_run_font(run)
    if align is not None:
        p.alignment = align
    return p


def add_heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_heading(level=level)
    run = p.add_run(text)
    set_run_font(run, east_asia="黑体", bold=True, color="2E74B5" if level < 3 else "1F4D78")


def add_bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.375)
    p.paragraph_format.first_line_indent = Inches(-0.194)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.208
    run = p.add_run(text)
    set_run_font(run)


def add_numbered(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.left_indent = Inches(0.375)
    p.paragraph_format.first_line_indent = Inches(-0.194)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.208
    run = p.add_run(text)
    set_run_font(run)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[int]) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_width(table)
    set_col_widths(table, widths)
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_shading(cell, "F4F6F9")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        set_run_font(r, east_asia="黑体", bold=True, size=10, color="1F4D78")
    for row in rows:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if len(text) > 8 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(text)
            set_run_font(r, size=10)
    doc.add_paragraph()


def extract_images() -> list[Path]:
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    src_doc = Document(SRC_WORK)
    paths = []
    for idx, rel in enumerate(src_doc.part.rels.values(), 1):
        if "image" in rel.reltype:
            suffix = Path(rel.target_ref).suffix or ".png"
            path = IMG_DIR / f"source_image_{idx}{suffix}"
            path.write_bytes(rel.target_part.blob)
            paths.append(path)
    return paths


def add_image(doc: Document, path: Path, caption: str, width: float) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(path), width=Inches(width))
    cp = doc.add_paragraph(style="CaptionCN")
    r = cp.add_run(caption)
    set_run_font(r, size=9, color="555555")


def build_doc() -> None:
    images = extract_images()
    doc = Document()
    configure_styles(doc)

    title = doc.add_paragraph()
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(3)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run("色·坛城")
    set_run_font(r, east_asia="黑体", size=26, bold=True, color="0B2545")

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(14)
    r = subtitle.add_run("基于坛城沙画与团体对话的参与式艺术治疗创作")
    set_run_font(r, east_asia="宋体", size=13, color="555555")

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.paragraph_format.space_after = Pt(18)
    r = meta.add_run("最终文稿｜作品阐释、理论基础、团体取向与实施方案")
    set_run_font(r, size=10, color="555555")

    if images:
        add_image(
            doc,
            images[0],
            "图 1 《色·坛城》作品总图：五色沙自中心向外铺陈，四门洞开，右缘圆环开始散为沙粒。",
            4.6,
        )

    add_heading(doc, "摘要", 1)
    add_p(
        doc,
        "《色·坛城》是一件以坛城沙画为视觉与行动原型、以表达性治疗连续体（Expressive Therapies Continuum, ETC）为心理加工框架、以团体对话为取向转化的参与式艺术治疗创作。作品不把坛城理解为可保存的曼荼罗图像，而把它还原为一种由多人共同铺设、共同观看、共同消解的过程性媒介。参与者以五色矿物彩沙在同心圆与四门结构中完成一座直径约 1.2 米的沙坛；随后围绕“失去、告别与放手”展开团体分享，并在最后共同扫除作品、将彩沙入水。由此，作品的疗愈重点从“完成一件美的图像”转向“共同经历一件美的事物如何消失”，从个体的情绪调节扩展为团体层面的普遍性、凝聚力与存在性经验。",
    )
    add_p(
        doc,
        "本文将《色·坛城》置于当代艺术与文化资源转化的语境中，依次论述其文化背景、理论基础、团体治疗取向的转化逻辑、实施流程、作品展示与预期成果。文稿同时明确其边界：本项目是一件受艺术治疗与团体治疗启发的参与式艺术作品，可用于公共教育、校园心理健康活动与文化体验场景；若面向临床或高风险人群，应由受训专业人员进行筛选、带领与风险处置。",
    )

    add_heading(doc, "一、背景：从被保存的填色页，到被亲手扫去的坛城", 1)
    add_p(
        doc,
        "“坛城”是梵文 mandala 的意译，原义与“圆”“中心”相关；在藏传佛教语境中，坛城被理解为宇宙秩序、觉悟品质与神圣居所的图像化呈现。藏语 dul-tson-kyil-khor 指“彩色沙粉之坛城”，其制作通常以严格的几何图样为基础，由受训僧人以细长金属漏斗 chak-pur 控制彩沙流速，一点一点铺出宫殿、四门、护轮、方位与本尊象征。每一种颜色、每一条线与每一个空间位置都并非任意装饰，而是与修法、宇宙观、方位、智慧和烦恼转化相关。",
    )
    add_p(
        doc,
        "坛城沙画最鲜明的精神并不止于繁复与美，而在于完成之后的消解。僧人耗费数日乃至数周完成沙坛，随后在仪式中将其扫除，彩沙被收拢、装瓶、倒入流水或自然环境之中。这个结尾昭示“一切有为之物皆无常”：图像的圆满不是为了永久占有，而是为了让观看者和制作者在亲眼见其归零时体认生成、盛放与消散的同一性。",
    )
    add_p(
        doc,
        "当曼荼罗进入西方心理治疗与大众减压文化后，它常被转化为一张预先印好的填色页。荣格重视的原本是亲手绘制圆形图像时，心理内容被组织、整合与象征化的过程；而大量“曼荼罗减压填色本”则把这一过程简化为对既有图案的上色，并把疗效寄托在完成后的图像留存上。《色·坛城》正是对这一转化的再转化：它把治疗的重量从“保存作品”挪回“经历过程”，尤其挪回完成之后亲手扫去作品的那一刻。",
    )
    add_p(
        doc,
        "因此，《色·坛城》不是对藏传坛城的宗教复制，也不是把异域形式作为视觉装饰使用。它以世俗化、当代艺术化的方式借鉴坛城沙画的三个核心特征：严格几何、五色彩沙、完成即消解。作品以尊重来源、注明边界、避免神圣形式消费化为前提，尝试把一项原本多被观看和记录的文化资源，转化为可被当代参与者亲手经验、共同讨论、并在心理层面发生触动的过程性艺术实践。",
    )

    add_heading(doc, "二、理论基础：色彩、几何与消解如何构成治疗机制", 1)
    add_heading(doc, "1. ETC 的“知觉／情感”双极层", 2)
    add_p(
        doc,
        "Hinz 的表达性治疗连续体将人与艺术材料互动时的信息加工分为由下而上的四个层面：动觉／感官、知觉／情感、认知／符号，以及整合前三者的创造层。对本作品最关键的是第二层“知觉／情感”双极结构。情感端倾向于以浓烈、流动、失控的色彩承载情绪；知觉端则以边界、对称、比例、闭合与秩序组织经验。二者彼此拉扯，又彼此需要。",
    )
    add_p(
        doc,
        "坛城沙画将这一机制实体化。彩沙是情绪的物质化：它有颜色、有重量、有颗粒感，会从指缝和漏斗中缓慢流下；坛城几何则是容器：同心圆、四门、护轮和对称轴让无形感受获得可见边界。参与者不是在纸面上“涂色”，而是在身体层面把情绪一点一点倒入秩序之中。由此，色彩作为情感进入，几何作为知觉接住，沙坛成为 ETC“知觉／情感”层的一座实体装置。",
    )
    add_p(
        doc,
        "这一机制也解释了为什么曼荼罗创作常被用于焦虑调节。圆形、对称与向心结构具有稳定注意、组织知觉与降低混乱感的作用；色彩选择与材料操作则允许情绪被表达而不必立即语言化。对难以直接说出口的压力、创伤、失落或纠结，艺术媒介先提供一个外部对象，随后语言才有可能围绕它展开。",
    )
    if len(images) > 1:
        add_image(
            doc,
            images[1],
            "图 2 表达性治疗连续体与本作的第五拍：前四层完成表达、组织、象征与整合，消解使“放下”成为可被身体经历的行动。",
            5.9,
        )

    add_heading(doc, "2. 从“创造层”到“消解层”", 2)
    add_p(
        doc,
        "荣格关于曼荼罗的论述强调圆形图像作为“自性”、完整与平衡的象征；ETC 中的创造层也强调不同加工层面的整合。然而，如果治疗只停在完成的图像上，便仍可能落入一种占有式的完整观：我完成了它、保存了它、它证明我获得了某种圆满。坛城沙画补上的正是这一点：圆满本身包含它的瓦解，完整并不排斥消散，反而通过消散被重新理解。",
    )
    add_p(
        doc,
        "因此，《色·坛城》在 ETC 的四层之上补入第五拍“消解”。这一拍不是附加表演，而是作品的核心治疗负载。参与者亲手扫去自己与他人共同完成的美的图像，在身体动作中练习对“放不下”的松动。它触及的不只是焦虑降低，更是无执、失去、告别、控制感让渡、以及对无常的承认。治疗意义不在于作品留下什么，而在于作品消失时参与者如何觉察自己的不舍、抗拒、空落或释然。",
    )

    add_heading(doc, "3. 三套色彩系统的并置", 2)
    add_p(
        doc,
        "由于坛城沙画本身由彩沙构成，色彩在本作中不是表面装饰，而是建材、情绪与象征的共同载体。作品并置三套色彩话语：藏传五方佛与烦恼转化、汉地五色五行、以及西方色彩心理学。三者不可简单等同，却能在同一粒沙上形成跨文化的互照：同一抹红色，在五行中关联火与南方，在五方佛体系中可指向阿弥陀佛、妙观察智与贪欲转化，在西方色彩心理中又关联唤起、激情与能量。",
    )
    add_table(
        doc,
        ["沙色", "藏传五方佛与所对治", "汉地五色五行", "西方色彩—情绪"],
        [
            ["白", "毗卢遮那；中央；对治愚痴", "白；金；西", "纯净、留白、中性背景"],
            ["蓝", "阿閦；对治嗔怒", "青；木；东", "镇静、内向、降低唤起"],
            ["黄", "宝生；对治我慢", "黄；土；中", "明亮、警觉、温暖"],
            ["红", "阿弥陀；对治贪欲", "赤；火；南", "唤起、激情、能量"],
            ["绿", "不空成就；对治嫉妒与怖畏", "与汉地黑／水／北体系不同，不作直接等同", "平衡、安抚、生机"],
        ],
        [900, 2820, 2300, 3220],
    )
    add_p(
        doc,
        "需要说明的是，藏传五色与汉地五色五行是两套不同系统，不能为了叙述便利而强行对应。本作取藏传五色作为沙的实际颜色与方位象征，汉地五行作为中国色彩宇宙观的并置参照，西方色彩心理学则提供情绪与生理唤起层面的解释。三者共同构成作品的色彩厚度。",
    )

    add_heading(doc, "三、团体治疗的取向转化：从个体调节到共同失去", 1)
    add_p(
        doc,
        "《色·坛城》的关键创新，并不只是把个人曼荼罗填色替换为沙画，也不只是把材料换成彩沙。更重要的是，它把西方语境中常见的个体化曼荼罗治疗，重新拉回坛城沙画本来具有的多人协作结构。传统沙坛城从来不是一个人安静完成一张图，而是由多人围绕同一中心、在同一时间节奏中共同铺设、共同守护、共同扫除。团体性并非外加的壳，而是媒介自身的内在属性。",
    )
    add_p(
        doc,
        "一旦进入团体，作品的心理主题便发生转向。一个人扫掉自己的图像，处理的是“我的东西”如何被放下；一群人扫掉共同完成的坛城，处理的则是“我们的东西”如何被共同告别。失去不再只是私人内部的情绪调节，而成为人与人之间可以被看见、回应和承载的共同经验。有人舍不得自己铺的区域，有人舍不得他人辛苦完成的部分，有人在别人开始扫除时感到被推动，有人在图像归零后突然意识到团体本身也终将解散。正是在这些反应之间，团体治疗的维度被打开。",
    )
    add_p(
        doc,
        "亚隆关于团体治疗疗效因子的理论可为这一转化提供解释。第一是普遍性：当参与者发现不只自己在扫除时迟疑、不舍或空落，孤立感会被削弱。第二是团体凝聚力：共同造物与共同毁物形成强烈的共享经历，使陌生人更快从并列的个体转为一个临时共同体。第三是存在性因子：坛城消解直接触及死亡、分离、不可逆、失控与独自面对等主题，这些主题在普通谈话中往往抽象而沉重，却能在沙被扫去的一刻具象化。",
    )
    add_p(
        doc,
        "因此，本作中的“治疗”不只发生在沙上，也发生在围绕沙展开的对话中。艺术创作在这里既是 art as therapy，即通过材料操作本身安顿情绪；也是 art psychotherapy，即将作品作为谈话媒介，由引导者把个人经验接入团体经验。真正具有原创性的不是“大家一起做一座坛城”，而是围绕“做完即毁”这一独特处境设计团体对话：你把哪件放不下的事放进了自己负责的区域？待会儿要扫掉它时，你已经在抗拒什么？刚才你舍不得的是自己铺的，还是别人铺的那一块？如果这座坛城也是这个团体最后一次相聚，你想对它说什么？",
    )
    add_p(
        doc,
        "这一取向也要求伦理上的诚实。集体消解可能强化疗愈，也可能剥夺个体控制权。对刚经历丧失、急性创伤或高度脆弱的人而言，被团体节奏推着“放手”可能造成二次伤害。因此，本作必须设置不被裹挟的出口：参与者可以选择只作为见证者，可以只倒水而不亲手扫除，可以在任何环节暂停；引导者需要在开始前说明边界、取得知情同意，并在过程中持续观察参与者的情绪承受度。若项目进入临床人群，应由注册艺术治疗师或受训心理专业人员带领。",
    )
    add_table(
        doc,
        ["团体因子", "在《色·坛城》中的触发方式", "引导者的工作重点"],
        [
            ["普遍性", "多人在扫除、告别或分享时发现相似的不舍、迟疑与空落。", "把个体表达温和串联为“我们中有人也有类似感受”。"],
            ["凝聚力", "共同铺沙、共同守护图像、共同面对其消失。", "保护团体节奏，鼓励互相见证而非评价作品好坏。"],
            ["存在性因子", "完成即毁使无常、失去、死亡、分离与控制感议题具象化。", "提出能触及告别主题的问题，同时避免强迫性暴露。"],
            ["安全边界", "集体行动可能让个体难以拒绝或退出。", "提供旁观、暂停、替代动作与后续支持路径。"],
        ],
        [1400, 4300, 3660],
    )

    add_heading(doc, "四、实施流程：一场以沙坛为媒介的团体对话工作坊", 1)
    add_p(
        doc,
        "本方案适用于美术馆公共教育、校园心理健康活动、文化体验空间或艺术治疗导向课程。建议 6 至 12 人为一组，配 1 名主引导者；若参与者情绪风险较高，应增加协同带领者。单场工作坊约 150 分钟，也可扩展为 4 至 6 次团体历程：前期建立安全与主题，中期共同铺设与对话，核心场次进行消解，最后一次处理团体本身的结束。",
    )
    if len(images) > 2:
        add_image(
            doc,
            images[2],
            "图 3 单场工作坊流程：从动觉／感官进入，经由几何、注色、命名与团体对话，最终走向共同消解。",
            6.1,
        )

    add_heading(doc, "1. 场域与材料", 2)
    add_p(
        doc,
        "场域以可绕行的方台为中心，台面置直径约 1.2 米的浅沙盘或深色坛底板。底稿以淡线预设同心圆、四门与主要分区，以降低参与门槛，同时保留参与者在色彩、密度与局部纹样上的选择空间。材料包括五色矿物彩沙、金属漏斗与刮棒、软帚、收沙器、清水钵、记录纸、计时器和清洁工具。空间宜安静、光线柔和，背景音保持极简，避免把体验推向表演化。",
    )
    add_p(
        doc,
        "开始前，引导者需说明三点：其一，本活动不是宗教仪轨，而是受坛城沙画启发的当代参与式艺术实践；其二，活动可能触及失去与告别，参与者有权暂停、旁观或选择替代动作；其三，团体分享以自愿为原则，彼此不解释、不评价、不传播他人私人内容。",
    )

    add_heading(doc, "2. 单场 150 分钟流程", 2)
    add_table(
        doc,
        ["环节", "时间", "ETC 层面", "行动内容", "团体对话重点"],
        [
            ["入场与铺沙", "25 分钟", "动觉／感官", "触摸、撒落、推抹彩沙，感受颗粒、温度、重量与流动。", "先不解释意义，让身体安顿下来。"],
            ["立界与几何", "30 分钟", "知觉", "沿底稿铺出同心圆、四门与护轮，强调缓慢、对齐和边界。", "讨论边界如何让情绪有地方被接住。"],
            ["注色与宣泄", "35 分钟", "情感", "凭当下感受选择颜色，向各区注入彩沙，允许深浅、疏密与力度差异。", "观察哪一种颜色被放大，哪一种颜色被回避。"],
            ["命名与观照", "25 分钟", "认知／符号", "绕坛观看，为自己铺得最多或最难放下的颜色命名。", "把个人情绪转成可被说出的象征语言。"],
            ["扫除与入水", "35 分钟", "消解", "共同从外缘向中心扫拢，将彩沙倒入水钵，沉默后分享。", "处理共同失去、告别、放手与团体终结。"],
        ],
        [1400, 1000, 1250, 3350, 2360],
    )

    add_heading(doc, "3. 引导语与关键提问", 2)
    add_bullet(doc, "入场时：“先不画什么。让手认识沙，注意它从指缝漏下去的那一下。”")
    add_bullet(doc, "立界时：“你在为待会儿要倒进去的情绪，先围一个能接住它的圈。”")
    add_bullet(doc, "注色时：“今天心里最满的是什么，就让那个颜色多一点；框还在，不会洒出去。”")
    add_bullet(doc, "命名时：“你倒得最多的是哪种色？如果给它起名，它是你最近哪一种心情？”")
    add_bullet(doc, "消解前：“待会儿它会被扫去。此刻你最舍不得的是哪一块，是自己铺的，还是别人铺的？”")
    add_bullet(doc, "消解后：“它本来就不为留下而做。刚才抹去它的那一下，你在哪里感到抗拒，又在哪里感到松动？”")

    add_heading(doc, "4. 记录、评估与安全", 2)
    add_p(
        doc,
        "记录方式应服务于反思，而非把坛城重新固定为可占有的成果。建议保留过程照片、局部细节、参与者自愿留下的一句话、团体最后的共同声音或文字片段。若用于研究或课程评估，可在工作坊前后采用简短状态焦虑自评，或记录情绪词汇、身体感受和团体凝聚感变化；有条件者可参考艺术创作降低皮质醇的研究思路进行非侵入式前后比较。但所有评估均应标注为教育与体验层面的观察，不作临床诊断。",
    )
    add_p(
        doc,
        "安全方面，需避免将“放下”道德化或进步化。参与者没有义务在一次活动中完成告别，也不必把舍不得视为失败。引导者的任务不是催促人们扫得更快，而是让每个人以可承受的速度看见自己的依恋、抗拒与选择。活动后应留出情绪回落时间，并提供校园心理中心、专业咨询或后续支持资源。",
    )

    add_heading(doc, "五、作品展示与预期成果", 1)
    add_heading(doc, "1. 作品形制与视觉呈现", 2)
    add_p(
        doc,
        "《色·坛城》的主体是一座直径约 1.2 米的圆形沙坛，置于及腰方台之上。参与者需要低头、俯身、绕台而行，使观看和制作都成为一种身体姿态。坛城由中心明点、蓝、黄、红、绿等彩环、素白护轮与四方门构成。外缘局部被设计为正在散开的圆环，提示观众：这不是一个为永久保存而完成的图像，而是一座完成之时即开始消散的坛城。",
    )
    add_p(
        doc,
        "作品的媒材为五色矿物彩沙。与纸面颜料相比，彩沙的颗粒感、重量、流动性与不可完全控制性使其更适合承载“无常”的主题。参与者可以努力铺得精准，却无法阻止沙粒滑落、混合、外溢；可以短暂完成一幅图像，却不能把它永久固定。材料自身不断提醒人：控制只是局部的，变化才是整体的。",
    )
    if images:
        add_image(
            doc,
            images[0],
            "图 4 作品完成状态与消解暗示：图像的秩序与右侧散落沙粒共同构成“圆满—瓦解”的张力。",
            4.9,
        )

    add_heading(doc, "2. 预期心理与艺术成果", 2)
    add_bullet(doc, "在动觉与感官层面，参与者通过触摸、倾倒、刮擦和绕行，把注意力从抽象思绪带回当下身体。")
    add_bullet(doc, "在知觉与情感层面，几何结构为情绪提供边界，彩沙则使情绪获得可见、可触、可分享的形式。")
    add_bullet(doc, "在认知与象征层面，参与者为颜色和区域命名，将难以直接表达的感受转化为语言、隐喻与故事。")
    add_bullet(doc, "在团体层面，共同造物与共同毁物激活普遍性、凝聚力和存在性反思，使“失去”从孤立经验变为可被共同见证的经验。")
    add_bullet(doc, "在文化转化层面，作品把坛城沙画从展柜中的被观看对象转化为当代公共艺术与心理教育中的参与式媒介。")

    add_p(
        doc,
        "最终留下的并不是沙坛本身，而是过程档案与参与者在消解之后的语言回声。可以将每位参与者在最后一轮分享中自愿留下的一句话录制或誊写，形成一段共同文本，作为作品的最终展示材料。坛城归零，团体也终将散去；作品真正保存的，是人在共同失去中曾经怎样彼此见证。",
        style="LeadCN",
    )

    add_heading(doc, "3. 项目边界与延展可能", 2)
    add_p(
        doc,
        "作为课程作品，《色·坛城》最适合被定位为“受艺术治疗与团体治疗启发的参与式艺术创作”，而不是完整临床治疗方案。它可以在公共项目中承担心理教育、情绪觉察、文化体验与团体反思功能；若扩展为临床团体，则需要完整的伦理审查、筛选访谈、危机预案、专业带领与持续督导。",
    )
    add_p(
        doc,
        "未来版本可发展为四至六次团体历程：第一次建立安全契约并讨论“我放不下什么”；第二次以色彩和区域分工进行个人投射；第三次共同完成坛城并处理协作中的边界；第四次进行消解与核心分享；第五次回到日常生活中的告别经验；最后一次将坛城消解与团体结束叠合，完成对“我们也会散”的处理。这样，坛城不只是一次活动的视觉中心，而成为一段团体历程的时间结构。",
    )

    add_heading(doc, "六、参考文献", 1)
    refs = [
        "Brown, K. W., & Ryan, R. M. (2003). The benefits of being present: Mindfulness and its role in psychological well-being. Journal of Personality and Social Psychology, 84(4), 822–848.",
        "Curry, N. A., & Kasser, T. (2005). Can coloring mandalas reduce anxiety? Art Therapy, 22(2), 81–85.",
        "Henderson, P., Rosen, D., & Mascaro, N. (2007). Empirical study on the healing nature of mandalas. Psychology of Aesthetics, Creativity, and the Arts, 1(3), 148–154.",
        "Hinz, L. D. (2020). Expressive Therapies Continuum: A Framework for Using Art in Therapy (2nd ed.). Routledge.",
        "Jung, C. G. (1959/1972). Mandala Symbolism. In The Collected Works of C. G. Jung.",
        "Kaimal, G., Ray, K., & Muniz, J. (2016). Reduction of cortisol levels and participants' responses following art making. Art Therapy, 33(2), 74–80.",
        "Lusebrink, V. B. (1990). Imagery and Visual Expression in Therapy. Plenum Press.",
        "Mantzios, M., & Giannou, K. (2018). When did coloring books become mindful? Exploring the effectiveness of a novel method of mindfulness-guided instructions for coloring books to increase mindfulness and decrease anxiety. Frontiers in Psychology, 9, 56.",
        "Sahdra, B. K., Shaver, P. R., & Brown, K. W. (2010). A scale to measure nonattachment: A Buddhist complement to Western research on attachment and adaptive functioning. Journal of Personality Assessment, 92(2), 116–127.",
        "van der Vennet, R., & Serice, S. (2012). Can coloring mandalas reduce anxiety? A replication study. Art Therapy, 29(2), 87–92.",
        "Yalom, I. D., & Leszcz, M. (2005). The Theory and Practice of Group Psychotherapy (5th ed.). Basic Books.",
        "吕少华（2023）。《“色彩心理实验”在〈形式基础〉课程教学中的创新实践》。《中国包装》。",
        "Drepung Gomang Monastery. Sand Mandala. 公开资料。",
        "Great Tibet Tour. Sand Mandalas. 公开资料。",
        "Ithaca College. Tradition of the Sand Mandala. 公开资料。",
        "Minneapolis Institute of Art. The Tibetan Sand Mandala: A Short History. 公开资料。",
        "Namgyal Monastery. Sand Mandala. 公开资料。",
        "World History Encyclopedia. Tibetan Sand Mandalas. 公开资料。",
    ]
    for ref in refs:
        add_p(doc, ref)

    # Quiet footer page numbers and title.
    for sec in doc.sections:
        footer = sec.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = footer.add_run("色·坛城｜")
        set_run_font(run, size=9, color="555555")
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = "PAGE"
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        r = OxmlElement("w:r")
        r.append(fld_begin)
        r.append(instr)
        r.append(fld_end)
        footer._p.append(r)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)


if __name__ == "__main__":
    build_doc()
    print(OUT)
