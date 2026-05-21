"""
Сборка аналитического отчёта об обстановке с пожарами
по Республике Дагестан за 4 месяца 2026 г. (в сравнении с АППГ — 4 мес. 2025 г.).
Структура повторяет федеральный отчёт МЧС России.
"""

import openpyxl
from collections import Counter
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL


FILE_2025 = "/root/.claude/uploads/20d46879-7ccf-4d97-89db-410f9d1bd61c/b69dc9c7-2025.xlsx"
FILE_2026 = "/root/.claude/uploads/20d46879-7ccf-4d97-89db-410f9d1bd61c/863539be-2026.xlsx"
OUT_PATH = "/home/user/analiz_und/Анализ_пожаров_РД_4_мес_2026.docx"


def load(fn):
    wb = openpyxl.load_workbook(fn, data_only=True)
    ws = wb.active
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(2, ws.max_row + 1):
        rows.append({headers[c - 1]: ws.cell(r, c).value for c in range(1, ws.max_column + 1)})
    return rows


def num(v):
    try:
        return int(v) if v else 0
    except Exception:
        return 0


def n_dead(r):
    return num(r.get("Количество погибших в КУП"))


def n_inj(r):
    return num(r.get("Количество травмированных в КУП"))


def cause_group(cause):
    if not cause:
        return "Иные причины"
    c = cause.lower()
    if "неосторожн" in c or "шалость" in c or "оставление источника" in c:
        return "Неосторожное обращение с огнем"
    if "электрическ" in c or "электрооборудован" in c or "статического электричества" in c:
        return "Аварийный режим работы электрических сетей и оборудования"
    if "печ" in c or "дымов" in c or "разделки перекрытия" in c:
        return "Нарушение правил устройства и эксплуатации печного оборудования"
    if "поджог" in c:
        return "Поджог"
    if "транспорт" in c:
        return "Нарушение правил устройства и эксплуатации транспортных средств"
    return "Иные причины"


def is_smoking(c):
    return c and "курени" in c.lower()


def is_kids(c):
    return c and "шалость" in c.lower()


def is_open(r):
    return r.get("Пожар на открытой территории") == "Да"


def is_urban(r):
    return r.get("Вид населенного пункта") == "Городская местность"


def is_rural(r):
    return r.get("Вид населенного пункта") == "Сельская местность"


def fpo(r):
    return r.get("Классификация по ФПО") or ""


def aggregate(rows):
    """Полный набор агрегатов по выборке."""
    n = len(rows)
    dead = sum(n_dead(r) for r in rows)
    inj = sum(n_inj(r) for r in rows)
    causes = Counter()
    smoke = 0
    kids = 0
    for r in rows:
        c = r.get("Причина пожара (общая)")
        causes[cause_group(c)] += 1
        if is_smoking(c):
            smoke += 1
        if is_kids(c):
            kids += 1
    return {"n": n, "dead": dead, "inj": inj, "causes": causes, "smoke": smoke, "kids": kids}


def pct(curr, prev):
    """Прирост в процентах. Возвращает строку '±X,Y%' с учётом краевых случаев."""
    if prev == 0 and curr == 0:
        return "0,0%"
    if prev == 0:
        return "+100,0%"
    p = (curr - prev) / prev * 100.0
    sign = "+" if p > 0 else ("-" if p < 0 else "")
    return f"{sign}{abs(p):.1f}".replace(".", ",") + "%"


def fmt_n(n):
    s = f"{n:,}".replace(",", " ")
    return s


def compare_line(label_curr, label_prev, curr, prev, unit=""):
    return f"{fmt_n(curr)} {unit} (АППГ — {fmt_n(prev)}, {pct(curr, prev)})"


def add_h(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14 if level <= 1 else 13)
    return p


def add_p(doc, text, bold_first=None, indent=True, justify=True):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.25)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)
    return p


def add_subitem(doc, text):
    """Маркированный пункт-причина."""
    p = doc.add_paragraph(style=None)
    p.paragraph_format.first_line_indent = Cm(1.25)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)
    return p


def write_causes_section(doc, intro, agg_c, agg_p):
    """Стандартный блок «Распределение пожаров по основным причинам»."""
    cc = agg_c["causes"]
    cp = agg_p["causes"]
    add_p(doc, intro)
    # 1. Неосторожное обращение с огнем (с раскрытием курение/детская шалость)
    add_subitem(
        doc,
        f"1. Неосторожное обращение с огнем — "
        f"{compare_line(None, None, cc['Неосторожное обращение с огнем'], cp['Неосторожное обращение с огнем'])}, "
        f"в том числе:"
    )
    add_subitem(
        doc,
        f"   • неосторожность при курении — "
        f"{compare_line(None, None, agg_c['smoke'], agg_p['smoke'])};"
    )
    add_subitem(
        doc,
        f"   • детская шалость — "
        f"{compare_line(None, None, agg_c['kids'], agg_p['kids'])}."
    )
    # 2. Электрика
    add_subitem(
        doc,
        f"2. Аварийный режим работы электрических сетей и оборудования — "
        f"{compare_line(None, None, cc['Аварийный режим работы электрических сетей и оборудования'], cp['Аварийный режим работы электрических сетей и оборудования'])}."
    )
    # 3. Печное
    add_subitem(
        doc,
        f"3. Нарушение правил устройства и эксплуатации печного оборудования — "
        f"{compare_line(None, None, cc['Нарушение правил устройства и эксплуатации печного оборудования'], cp['Нарушение правил устройства и эксплуатации печного оборудования'])}."
    )
    # 4. Поджог
    add_subitem(
        doc,
        f"4. Поджог — "
        f"{compare_line(None, None, cc['Поджог'], cp['Поджог'])}."
    )
    # 5. ТС
    add_subitem(
        doc,
        f"5. Нарушение правил устройства и эксплуатации транспортных средств — "
        f"{compare_line(None, None, cc['Нарушение правил устройства и эксплуатации транспортных средств'], cp['Нарушение правил устройства и эксплуатации транспортных средств'])}."
    )
    # 6. Иные
    add_subitem(
        doc,
        f"6. Иные причины — "
        f"{compare_line(None, None, cc['Иные причины'], cp['Иные причины'])}."
    )


def set_cell(cell, text, bold=False, align="center"):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    para = cell.paragraphs[0]
    para.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
    run = para.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    if bold:
        run.bold = True


def add_summary_table(doc, c, p):
    """Сводная таблица: пожары/погибшие/травмированные с разбивкой по локациям."""
    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    set_cell(hdr[0], "Показатель", bold=True)
    set_cell(hdr[1], "4 мес. 2026", bold=True)
    set_cell(hdr[2], "4 мес. 2025 (АППГ)", bold=True)
    set_cell(hdr[3], "Динамика", bold=True)

    def row(label, curr, prev):
        cells = tbl.add_row().cells
        set_cell(cells[0], label, align="left")
        set_cell(cells[1], fmt_n(curr))
        set_cell(cells[2], fmt_n(prev))
        set_cell(cells[3], pct(curr, prev))

    row("Всего пожаров", c["all"]["n"], p["all"]["n"])
    row("    в т.ч. в городской местности", c["urb"]["n"], p["urb"]["n"])
    row("    в т.ч. в сельской местности", c["rur"]["n"], p["rur"]["n"])
    row("    в т.ч. в зданиях и сооружениях", c["bld"]["n"], p["bld"]["n"])
    row("    в т.ч. на открытых территориях", c["opn"]["n"], p["opn"]["n"])
    row("Погибло, чел.", c["all"]["dead"], p["all"]["dead"])
    row("Травмировано, чел.", c["all"]["inj"], p["all"]["inj"])


def add_residential_table(doc, d_c, d_p):
    tbl = doc.add_table(rows=1, cols=7)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    set_cell(hdr[0], "Объект пожара", bold=True)
    set_cell(hdr[1], "Кол-во пожаров, ед.", bold=True)
    set_cell(hdr[2], "АППГ", bold=True)
    set_cell(hdr[3], "Динамика", bold=True)
    set_cell(hdr[4], "Погибло, чел.", bold=True)
    set_cell(hdr[5], "АППГ", bold=True)
    set_cell(hdr[6], "Травмировано, чел.", bold=True)

    def fpo_starts(rows, code):
        sub = [r for r in rows if fpo(r).startswith(code)]
        return len(sub), sum(n_dead(r) for r in sub), sum(n_inj(r) for r in sub)

    items = [
        ("Ф1.4 — одноквартирные (блокированные) жилые дома", "Ф1.4"),
        ("Ф1.3 — многоквартирные жилые дома (общежития кварт. типа)", "Ф1.3"),
        ("Ф1.2 — гостиницы, общежития", "Ф1.2"),
        ("Ф1.1 — здания ДОО, домов престарелых, мед. стационаров", "Ф1.1"),
        ("Ф3 — общественные (торговля, питание, спорт)", "Ф3"),
        ("Ф4 — образовательные, офисные", "Ф4"),
        ("Ф5 — производственные, складские, с/х", "Ф5"),
    ]
    for label, code in items:
        nc, dc, ic = fpo_starts(d_c, code)
        np_, dp, ip = fpo_starts(d_p, code)
        cells = tbl.add_row().cells
        set_cell(cells[0], label, align="left")
        set_cell(cells[1], str(nc))
        set_cell(cells[2], str(np_))
        set_cell(cells[3], pct(nc, np_))
        set_cell(cells[4], str(dc))
        set_cell(cells[5], str(dp))
        set_cell(cells[6], str(ic))


def open_breakdown(rows):
    cnt = Counter()
    for r in rows:
        name = (r.get("Наименование объекта") or "").lower()
        if "мусор" in name or "отход" in name or "бытов" in name or "контейнер" in name or "бак" in name:
            cnt["Бытовые отходы (в т.ч. в контейнерах и баках)"] += 1
        elif (
            "трав" in name
            or "стерн" in name
            or "камыш" in name
            or "сух" in name
            or "ландшафт" in name
            or "термическ" in name
            or "пожнивн" in name
            or "растительност" in name
            or "лес" in name
        ):
            cnt["Горение сухой растительности (трава, стерня, пожнивные остатки)"] += 1
        else:
            cnt["Иные объекты"] += 1
    return cnt


def main():
    rows25 = load(FILE_2025)
    rows26 = load(FILE_2026)

    def build(rows):
        return {
            "all": aggregate(rows),
            "urb": aggregate([r for r in rows if is_urban(r)]),
            "rur": aggregate([r for r in rows if is_rural(r)]),
            "bld": aggregate([r for r in rows if not is_open(r)]),
            "opn": aggregate([r for r in rows if is_open(r)]),
        }

    c = build(rows26)
    p = build(rows25)

    doc = Document()
    # base style
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(
        "Анализ обстановки с пожарами и их последствиями\n"
        "на территории Республики Дагестан\n"
        "за 4 месяца 2026 года"
    )
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(16)

    # 1. Общая обстановка
    add_h(doc, "1. Общая обстановка с пожарами и их последствиями", level=1)
    a_c, a_p = c["all"], p["all"]
    add_p(
        doc,
        f"На территории Республики Дагестан за 4 месяца 2026 года зарегистрировано "
        f"{fmt_n(a_c['n'])} пожаров (АППГ — {fmt_n(a_p['n'])}, {pct(a_c['n'], a_p['n'])}), "
        f"на которых погибло {fmt_n(a_c['dead'])} человек "
        f"(АППГ — {fmt_n(a_p['dead'])}, {pct(a_c['dead'], a_p['dead'])}), "
        f"получили травмы {fmt_n(a_c['inj'])} человек "
        f"(АППГ — {fmt_n(a_p['inj'])}, {pct(a_c['inj'], a_p['inj'])})."
    )
    add_p(doc, "Сводные показатели представлены в таблице 1.")
    pcap = doc.add_paragraph()
    pcap.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pcap.add_run("Таблица 1").italic = True
    add_summary_table(doc, c, p)

    # 2. Распределение по основным причинам — всего по РД
    add_h(doc, "2. Распределение пожаров по основным причинам", level=1)
    write_causes_section(
        doc,
        "Распределение пожаров по основным причинам в целом по Республике Дагестан:",
        c["all"], p["all"],
    )

    # 3. Городская местность
    add_h(doc, "3. Обстановка с пожарами и их последствиями в городской местности", level=1)
    u_c, u_p = c["urb"], p["urb"]
    add_p(
        doc,
        f"В городской местности зарегистрировано {fmt_n(u_c['n'])} пожаров "
        f"(АППГ — {fmt_n(u_p['n'])}, {pct(u_c['n'], u_p['n'])}), на которых погибло "
        f"{fmt_n(u_c['dead'])} человек (АППГ — {fmt_n(u_p['dead'])}, {pct(u_c['dead'], u_p['dead'])}), "
        f"получили травмы {fmt_n(u_c['inj'])} человек "
        f"(АППГ — {fmt_n(u_p['inj'])}, {pct(u_c['inj'], u_p['inj'])})."
    )
    write_causes_section(doc, "Основными причинами пожаров в городской местности являются:", u_c, u_p)

    # 4. Сельская местность
    add_h(doc, "4. Обстановка с пожарами и их последствиями в сельской местности", level=1)
    r_c, r_p = c["rur"], p["rur"]
    add_p(
        doc,
        f"В сельской местности зарегистрировано {fmt_n(r_c['n'])} пожаров "
        f"(АППГ — {fmt_n(r_p['n'])}, {pct(r_c['n'], r_p['n'])}), на которых погибло "
        f"{fmt_n(r_c['dead'])} человек (АППГ — {fmt_n(r_p['dead'])}, {pct(r_c['dead'], r_p['dead'])}), "
        f"получили травмы {fmt_n(r_c['inj'])} человек "
        f"(АППГ — {fmt_n(r_p['inj'])}, {pct(r_c['inj'], r_p['inj'])})."
    )
    write_causes_section(doc, "Основными причинами пожаров в сельской местности являются:", r_c, r_p)

    # 5. Здания и сооружения
    add_h(doc, "5. Обстановка с пожарами и их последствиями в зданиях и сооружениях", level=1)
    add_h(doc, "5.1. Общие сведения", level=2)
    b_c, b_p = c["bld"], p["bld"]
    add_p(
        doc,
        f"В зданиях и сооружениях на территории Республики Дагестан произошло "
        f"{fmt_n(b_c['n'])} пожаров (АППГ — {fmt_n(b_p['n'])}, {pct(b_c['n'], b_p['n'])}), "
        f"на которых погибло {fmt_n(b_c['dead'])} человек "
        f"(АППГ — {fmt_n(b_p['dead'])}, {pct(b_c['dead'], b_p['dead'])}), "
        f"получили травмы {fmt_n(b_c['inj'])} человек "
        f"(АППГ — {fmt_n(b_p['inj'])}, {pct(b_c['inj'], b_p['inj'])})."
    )
    write_causes_section(doc, "Распределение пожаров по основным причинам в зданиях и сооружениях:", b_c, b_p)

    add_h(doc, "5.2. Пожары в зданиях жилого назначения", level=2)
    bld26 = [r for r in rows26 if not is_open(r)]
    bld25 = [r for r in rows25 if not is_open(r)]
    f14_26 = [r for r in bld26 if fpo(r).startswith("Ф1.4")]
    f14_25 = [r for r in bld25 if fpo(r).startswith("Ф1.4")]
    f13_26 = [r for r in bld26 if fpo(r).startswith("Ф1.3")]
    f13_25 = [r for r in bld25 if fpo(r).startswith("Ф1.3")]

    def stat(rs):
        return len(rs), sum(n_dead(r) for r in rs), sum(n_inj(r) for r in rs)

    n14c, d14c, i14c = stat(f14_26)
    n14p, d14p, i14p = stat(f14_25)
    n13c, d13c, i13c = stat(f13_26)
    n13p, d13p, i13p = stat(f13_25)

    add_p(
        doc,
        f"Наибольшее количество пожаров данной категории произошло в одноквартирных жилых домах "
        f"(в т.ч. блокированных) — {fmt_n(n14c)} пожаров (АППГ — {fmt_n(n14p)}, {pct(n14c, n14p)}), "
        f"на которых погибло {fmt_n(d14c)} человек (АППГ — {fmt_n(d14p)}, {pct(d14c, d14p)}), "
        f"получили травмы {fmt_n(i14c)} человек (АППГ — {fmt_n(i14p)}, {pct(i14c, i14p)})."
    )
    add_p(
        doc,
        f"В многоквартирных жилых домах — {fmt_n(n13c)} пожаров "
        f"(АППГ — {fmt_n(n13p)}, {pct(n13c, n13p)}), на которых погибло "
        f"{fmt_n(d13c)} человек (АППГ — {fmt_n(d13p)}, {pct(d13c, d13p)}), "
        f"получили травмы {fmt_n(i13c)} человек (АППГ — {fmt_n(i13p)}, {pct(i13c, i13p)})."
    )

    pcap = doc.add_paragraph()
    pcap.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pcap.add_run("Таблица 2 — Распределение пожаров по объектам").italic = True
    add_residential_table(doc, bld26, bld25)

    # Образовательные
    add_h(doc, "5.3. Пожары в зданиях образовательных организаций", level=2)
    edu26 = [r for r in rows26 if fpo(r).startswith("Ф4.1") or fpo(r).startswith("Ф1.1")]
    edu25 = [r for r in rows25 if fpo(r).startswith("Ф4.1") or fpo(r).startswith("Ф1.1")]
    ne_c, de_c, ie_c = stat(edu26)
    ne_p, de_p, ie_p = stat(edu25)
    add_p(
        doc,
        f"В зданиях образовательных организаций произошло {fmt_n(ne_c)} пожаров "
        f"(АППГ — {fmt_n(ne_p)}, {pct(ne_c, ne_p)}), погибло {fmt_n(de_c)} человек "
        f"(АППГ — {fmt_n(de_p)}, {pct(de_c, de_p)}), травмировано {fmt_n(ie_c)} человек "
        f"(АППГ — {fmt_n(ie_p)}, {pct(ie_c, ie_p)})."
    )

    # Здравоохранения/соц.
    add_h(doc, "5.4. Пожары на объектах здравоохранения и социального обслуживания", level=2)
    # В классификаторе Ф1.1 включает мед. стационары, Ф4.1 — образовательные.
    # Для здрав./соцобслуживания — Ф1.1 (мед/дома престарелых)
    med26 = [r for r in rows26 if "медицин" in (r.get("Наименование объекта") or "").lower()
             or "больниц" in (r.get("Наименование объекта") or "").lower()
             or "соц" in (r.get("Наименование объекта") or "").lower()]
    med25 = [r for r in rows25 if "медицин" in (r.get("Наименование объекта") or "").lower()
             or "больниц" in (r.get("Наименование объекта") or "").lower()
             or "соц" in (r.get("Наименование объекта") or "").lower()]
    nm_c, dm_c, im_c = stat(med26)
    nm_p, dm_p, im_p = stat(med25)
    add_p(
        doc,
        f"На объектах здравоохранения и социальной защиты произошло {fmt_n(nm_c)} пожаров "
        f"(АППГ — {fmt_n(nm_p)}, {pct(nm_c, nm_p)}), погибших — {fmt_n(dm_c)} (АППГ — {fmt_n(dm_p)}), "
        f"травмировано — {fmt_n(im_c)} (АППГ — {fmt_n(im_p)})."
    )

    # 6. Открытые территории
    add_h(doc, "6. Обстановка с пожарами на открытых территориях", level=1)
    o_c, o_p = c["opn"], p["opn"]
    add_p(
        doc,
        f"На открытых территориях произошло {fmt_n(o_c['n'])} пожаров "
        f"(АППГ — {fmt_n(o_p['n'])}, {pct(o_c['n'], o_p['n'])}), на которых погиб "
        f"{fmt_n(o_c['dead'])} человек (АППГ — {fmt_n(o_p['dead'])}, {pct(o_c['dead'], o_p['dead'])}), "
        f"получили травмы {fmt_n(o_c['inj'])} человек (АППГ — {fmt_n(o_p['inj'])}, "
        f"{pct(o_c['inj'], o_p['inj'])})."
    )
    opn26 = [r for r in rows26 if is_open(r)]
    opn25 = [r for r in rows25 if is_open(r)]
    obj_c = open_breakdown(opn26)
    obj_p = open_breakdown(opn25)
    add_p(doc, "Распределение по объектам пожаров на открытых территориях:")
    for k in [
        "Бытовые отходы (в т.ч. в контейнерах и баках)",
        "Горение сухой растительности (трава, стерня, пожнивные остатки)",
        "Иные объекты",
    ]:
        add_subitem(
            doc,
            f"• {k} — {compare_line(None, None, obj_c.get(k, 0), obj_p.get(k, 0))}."
        )
    write_causes_section(doc, "Распределение по основным причинам пожаров на открытых территориях:", o_c, o_p)

    # 7. Выводы / отрицательные показатели
    add_h(doc, "7. Выводы. Отрицательные показатели обстановки", level=1)
    neg = []
    if a_c["n"] > a_p["n"]:
        neg.append(f"рост общего количества пожаров на {pct(a_c['n'], a_p['n'])}")
    if a_c["dead"] > a_p["dead"]:
        neg.append(f"рост числа погибших на {pct(a_c['dead'], a_p['dead'])}")
    if a_c["inj"] > a_p["inj"]:
        neg.append(f"рост числа травмированных на {pct(a_c['inj'], a_p['inj'])}")
    if u_c["n"] > u_p["n"]:
        neg.append(f"рост пожаров в городской местности на {pct(u_c['n'], u_p['n'])}")
    if b_c["n"] > b_p["n"]:
        neg.append(f"рост пожаров в зданиях и сооружениях на {pct(b_c['n'], b_p['n'])}")
    if c["all"]["causes"]["Аварийный режим работы электрических сетей и оборудования"] > \
            p["all"]["causes"]["Аварийный режим работы электрических сетей и оборудования"]:
        neg.append(
            "рост пожаров по причине аварийного режима работы электрических сетей и оборудования "
            f"({pct(c['all']['causes']['Аварийный режим работы электрических сетей и оборудования'], p['all']['causes']['Аварийный режим работы электрических сетей и оборудования'])})"
        )

    if neg:
        add_p(doc, "К отрицательным показателям по итогам 4 месяцев 2026 года относятся:")
        for item in neg:
            add_subitem(doc, f"• {item};")
    else:
        add_p(doc, "По всем основным показателям зафиксировано снижение по сравнению с АППГ.")

    # Общий вывод
    pos = []
    if a_c["n"] < a_p["n"]:
        pos.append(f"снижение общего количества пожаров на {pct(a_c['n'], a_p['n'])}")
    if a_c["dead"] < a_p["dead"]:
        pos.append(f"снижение числа погибших на {pct(a_c['dead'], a_p['dead'])}")
    if a_c["inj"] < a_p["inj"]:
        pos.append(f"снижение числа травмированных на {pct(a_c['inj'], a_p['inj'])}")
    if o_c["n"] < o_p["n"]:
        pos.append(f"снижение количества пожаров на открытых территориях на {pct(o_c['n'], o_p['n'])}")
    if pos:
        add_p(doc, "Положительная динамика отмечается по следующим показателям:")
        for item in pos:
            add_subitem(doc, f"• {item};")

    doc.save(OUT_PATH)
    print(f"OK: {OUT_PATH}")


if __name__ == "__main__":
    main()
