from pathlib import Path
from PIL import Image
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.shared import Inches

from tests.fixtures_util import make_sample_docx
from tools.config import BodyStart, TitleField, TitleFields
from tools.replace_body import replace_body
from tools.screenshot import mark_ok, register_image


def _cw_tf() -> TitleFields:
    return TitleFields(
        fields={"student_name": TitleField("Петров Пётр Петрович", "student.full_name")},
        body_start=BodyStart("heading_text", "ВВЕДЕНИЕ"),
        figure_caption="Рисунок {n} — {caption}",
        table_caption="Таблица {n} — {caption}",
        confirmed=True,
        listing_caption="Листинг {n} — {caption}",
        numbering="section",
        document_mode="coursework",
    )


def _make_two_section_sample(tmp_path: Path):
    work = tmp_path / "cw"
    shots = work / "screenshots"
    work.mkdir(parents=True, exist_ok=True)
    img1 = tmp_path / "fig1.png"
    img2 = tmp_path / "fig2.png"
    Image.new("RGB", (80, 40), (200, 30, 30)).save(img1)
    Image.new("RGB", (80, 40), (30, 30, 200)).save(img2)
    register_image(img1, shots, "Схема 1", "other", slug="s1")
    register_image(img2, shots, "Схема 2", "other", slug="s2")
    mark_ok(shots, "01-s1.png")
    mark_ok(shots, "02-s2.png")

    docx = work / "report.docx"
    make_sample_docx(docx, image=img1)
    doc = Document(str(docx))
    # Replace first section content with Title + TZ and add second section for body
    body = doc.element.body
    for ch in list(body):
        if ch.tag != qn("w:sectPr"):
            body.remove(ch)
    doc.add_paragraph("Титул: Петров Пётр Петрович")
    doc.add_page_break()
    doc.add_paragraph("ЗАДАНИЕ на выполнение курсовой работы")
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec2.footer.is_linked_to_previous = False
    sec2.footer.paragraphs[0].text = "SEC2_FOOTER"

    doc.add_heading("ВВЕДЕНИЕ", level=1)
    doc.add_paragraph("Старое введение.")
    doc.add_heading("1 ЗАГОЛОВОК", level=1)
    doc.add_heading("1.1 Подраздел", level=2)
    b = doc.add_paragraph("Образец основного текста.")
    b.paragraph_format.first_line_indent = doc.paragraphs[-1].paragraph_format.first_line_indent
    p = doc.add_paragraph()
    p.add_run().add_picture(str(img1), width=Inches(1.5))
    cap = doc.add_paragraph("Рисунок 1.1 — Образец")
    cap.runs[0].bold = True
    doc.add_paragraph("Таблица 1.1 — Образец")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Колонка 1"
    tbl.cell(0, 1).text = "Колонка 2"
    doc.save(str(docx))
    return work, docx


def test_replace_body_preserves_section1_and_appends_in_section2(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nАктуальность работы.\n\n"
        "# 1 ИССЛЕДОВАНИЕ\n\nТекст главы.\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    assert len(doc.sections) == 2
    assert doc.sections[1].footer.paragraphs[0].text == "SEC2_FOOTER"
    joined = "\n".join(p.text for p in doc.paragraphs)
    assert "Титул: Петров Пётр Петрович" in joined
    assert "ЗАДАНИЕ на выполнение курсовой работы" in joined
    assert "Старое введение." not in joined
    assert "Актуальность работы." in joined
    # Ensure СОДЕРЖАНИЕ appears after section 1 break, not before it
    children = list(doc.element.body)
    sec1_idx = next(
        i for i, ch in enumerate(children)
        if ch.tag == qn("w:p") and ch.find(".//" + qn("w:sectPr")) is not None
    )
    toc_idx = next(
        i for i, ch in enumerate(children)
        if ch.tag == qn("w:p") and "СОДЕРЖАНИЕ" in "".join(t.text or "" for t in ch.findall(".//" + qn("w:t")))
    )
    assert toc_idx > sec1_idx


def test_section_numbering_resets_per_chapter_and_appendix(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nВводный текст.\n\n"
        "# 1 ИССЛЕДОВАНИЕ ПРЕДМЕТНОЙ ОБЛАСТИ\n\n"
        "Перед рисунком 1.1.\n\n"
        "![Схема 1](screenshots/01-s1.png)\n\n"
        "Перед таблицей 1.1.\n\n"
        "Таблица: Сравнение аналогов\n\n"
        "| Решение | Плюсы |\n| --- | --- |\n| X | Y |\n\n"
        "# 2 ПРОЕКТИРОВАНИЕ\n\n"
        "Перед рисунком 2.1.\n\n"
        "![Схема 2](screenshots/02-s2.png)\n\n"
        "Перед таблицей 2.1.\n\n"
        "Таблица: Схема БД\n\n"
        "| Поле | Тип |\n| --- | --- |\n| id | bigint |\n\n"
        "# ПРИЛОЖЕНИЯ\n\n"
        "Приложение А Листинг кода\n\n"
        "# Приложение А — Листинг кода\n\n"
        "Листинг: Фрагмент плагина\n\n"
        "```php\n<?php echo 1;\n```\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    joined = "\n".join(p.text for p in doc.paragraphs)
    assert "Рисунок 1.1 — Схема 1" in joined
    assert "Таблица 1.1 — Сравнение аналогов" in joined
    assert "Рисунок 2.1 — Схема 2" in joined
    assert "Таблица 2.1 — Схема БД" in joined
    assert "Листинг А.1 — Фрагмент плагина" in joined


def test_h3_coursework_style_and_excluded_from_toc(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nТекст.\n\n"
        "# 1 ИССЛЕДОВАНИЕ\n\n"
        "## 1.1 Технологии\n\n"
        "### 1.1.1 Выбор стека\n\n"
        "Абзац пункта.\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    h3 = next(p for p in doc.paragraphs if p.text.strip() == "1.1.1 Выбор стека")
    assert h3.style.name not in {"Heading 1", "Heading 2"}
    rPr = h3.runs[0]._element.find(qn("w:rPr"))
    assert rPr is not None and rPr.find(qn("w:sz")).get(qn("w:val")) == "28"
    assert rPr.find(qn("w:b")) is not None
    ind = h3._element.find(qn("w:pPr")).find(qn("w:ind"))
    assert ind is not None and ind.get(qn("w:left")) == "709"
    jc = h3._element.find(qn("w:pPr")).find(qn("w:jc"))
    assert jc is not None and jc.get(qn("w:val")) == "left"

    sdt = doc.element.body.find(qn("w:sdt"))
    assert sdt is not None
    toc_text = "".join(t.text or "" for t in sdt.findall(".//" + qn("w:t")))
    assert "1 ИССЛЕДОВАНИЕ" in toc_text
    assert "1.1 Технологии" in toc_text
    assert "1.1.1 Выбор стека" not in toc_text


def test_bibliography_subheaders_excluded_from_toc_and_entries_separate(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nТекст [1].\n\n"
        "# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "## ВВЕДЕНИЕ\n\n"
        "1. Первый источник.\n\n"
        "2. Второй источник.\n\n"
        "## 1. ГЛАВА 1. ИССЛЕДОВАНИЕ ПРЕДМЕТНОЙ ОБЛАСТИ\n\n"
        "1.1. Третий источник.\n\n"
        "1.2. Четвёртый источник.\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    sdt = doc.element.body.find(qn("w:sdt"))
    toc_text = "".join(t.text or "" for t in sdt.findall(".//" + qn("w:t")))
    assert "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in toc_text
    assert "1. ГЛАВА 1. ИССЛЕДОВАНИЕ ПРЕДМЕТНОЙ ОБЛАСТИ" not in toc_text

    sub = next(p for p in doc.paragraphs if p.text.strip() == "1. ГЛАВА 1. ИССЛЕДОВАНИЕ ПРЕДМЕТНОЙ ОБЛАСТИ")
    jc = sub._element.find(qn("w:pPr")).find(qn("w:jc"))
    assert jc is not None and jc.get(qn("w:val")) == "center"
    texts = [p.text.strip() for p in doc.paragraphs]
    assert "1. Первый источник." in texts
    assert "2. Второй источник." in texts
    assert "1.1. Третий источник." in texts
    assert "1.2. Четвёртый источник." in texts


def test_appendix_two_line_header_and_section_reset(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nСм. Приложение А.\n\n"
        "# ПРИЛОЖЕНИЯ\n\n"
        "Приложение А Листинг кода\n\n"
        "# Приложение А — Листинг кода\n\n"
        "Листинг: Файл темы\n\n"
        "```php\n<?php // test\n```\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    paras = doc.paragraphs
    texts = [p.text.strip() for p in paras if p.text.strip()]
    idx_a = texts.index("Приложение А")
    assert texts[idx_a + 1] == "Листинг кода"
    idx_pa = next(i for i, p in enumerate(paras) if p.text.strip() == "Приложение А")
    p_a = paras[idx_pa]
    p_title = paras[idx_pa + 1]
    assert p_a._element.find(qn("w:pPr")).find(qn("w:pageBreakBefore")) is not None
    assert p_a.runs[0]._element.find(qn("w:rPr")).find(qn("w:b")) is not None
    assert p_title.runs[0]._element.find(qn("w:rPr")).find(qn("w:b")) is None


def test_continue_tables_dotted_caption_n_and_apply_splits(tmp_path: Path):
    from tools.continue_tables import _apply_splits, _caption_n

    assert _caption_n("Таблица 1.2 — Стек технологий") == "1.2"
    assert _caption_n("Таблица А.1 — Матрица") == "А.1"

    doc = Document()
    doc.add_paragraph("Таблица 1.2 — Стек")
    tbl = doc.add_table(rows=4, cols=2)
    for i, row in enumerate(tbl.rows):
        row.cells[0].text = "Критерий" if i == 0 else f"k-{i}"
        row.cells[1].text = "Значение" if i == 0 else f"v-{i}"
    path = tmp_path / "split.docx"
    doc.save(path)

    applied = _apply_splits(path, [{"ti": 0, "split_row": 2, "n": "1.2"}])
    assert applied == 1
    out = Document(str(path))
    texts = [p.text.strip() for p in out.paragraphs]
    assert "Продолжение Таблицы 1.2" in texts


def test_fit_figures_dotted_caption_apply(tmp_path: Path):
    from tools.fit_figures import _apply_fits

    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nТекст.\n\n"
        "# 1 ПЕРВАЯ ГЛАВА\n\nПеред рисунком 1.1.\n\n"
        "![Первый](screenshots/01-s1.png)\n\n"
        "Перед рисунком 1.2.\n\n"
        "![Второй](screenshots/02-s2.png)\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    wp_extent = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"

    def _cy_for(cap_prefix: str) -> int:
        for p in doc.paragraphs:
            if p._element.find(".//" + qn("w:drawing")) is None:
                continue
            nxt = p._element.getnext()
            if nxt is not None and (nxt.xpath("string()") or "").startswith(cap_prefix):
                return int(p._element.find(".//" + wp_extent).get("cy"))
        raise AssertionError(f"not found: {cap_prefix}")

    cy11_0 = _cy_for("Рисунок 1.1")
    cy12_0 = _cy_for("Рисунок 1.2")
    target = max(1, cy12_0 // 2)
    assert _apply_fits(docx, [{"n": "1.2", "cy": target}]) == 1

    doc = Document(str(docx))
    assert _cy_for("Рисунок 1.1") == cy11_0
    assert _cy_for("Рисунок 1.2") == target


def test_table_column_width_protects_longest_single_word(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# 1 ИССЛЕДОВАНИЕ\n\n"
        "Таблица: Сравнение сервисов\n\n"
        "| Имя | Формат | Аудитория | Функции | Язык | Доступ |\n"
        "| --- | --- | --- | --- | --- | --- |\n"
        "| Скороговорун | Мобильное ПО | Справочник скороговорок и орфоэпия для широкой аудитории РФ | Нет автоматического разбора темпа, пауз и согласных | Только русский язык в базе текстов | Требует установки клиента и создания профиля |\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    tbl = doc.tables[-1]
    widths = [
        int(col.get(qn("w:w")))
        for col in tbl._element.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    ]
    tbl_w = int(tbl._element.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")))
    assert sum(widths) == tbl_w
    assert widths[0] >= 1500


def test_coursework_figure_uses_larger_max_height_budget(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# 1 ПЕРВАЯ ГЛАВА\n\nТекст.\n\n"
        "![Схема](screenshots/01-s1.png)\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    wp_extent = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
    cy = None
    for p in doc.paragraphs:
        if p._element.find(".//" + qn("w:drawing")) is None:
            continue
        nxt = p._element.getnext()
        if nxt is not None and (nxt.xpath("string()") or "").startswith("Рисунок 1.1"):
            cy = int(p._element.find(".//" + wp_extent).get("cy"))
    assert cy is not None and cy > 2_400_000


def test_emit_gap_preserves_heading_spacing_and_page_breaks(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# 1 ПЕРВАЯ ГЛАВА\n\n"
        "Текст перед таблицей.\n\n"
        "Таблица: Проба\n\n"
        "| К1 | К2 |\n"
        "| --- | --- |\n"
        "| а | б |\n\n"
        "## 1.1 Подраздел после таблицы\n\n"
        "Ещё таблица.\n\n"
        "Таблица: Вторая\n\n"
        "| К1 | К2 |\n"
        "| --- | --- |\n"
        "| в | г |\n\n"
        "# 2 ВТОРАЯ ГЛАВА\n\n"
        "Текст второй главы.\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    h2 = next(p for p in doc.paragraphs if p.text.strip() == "1.1 Подраздел после таблицы")
    h2_sp = h2._element.find(qn("w:pPr")).find(qn("w:spacing"))
    assert int(h2_sp.get(qn("w:before"))) >= 850

    h1_2 = next(p for p in doc.paragraphs if p.text.strip() == "2 ВТОРАЯ ГЛАВА")
    h1_pPr = h1_2._element.find(qn("w:pPr"))
    assert h1_pPr.find(qn("w:pageBreakBefore")) is not None
    h1_sp = h1_pPr.find(qn("w:spacing"))
    assert h1_sp is None or int(h1_sp.get(qn("w:before") or 0)) == 0


def test_coursework_dash_list_has_tab_stop_and_tab(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text(
        "# ВВЕДЕНИЕ\n\nЗадачи:\n\n- первая задача списка;\n\n- вторая задача списка.\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    doc = Document(str(docx))
    dash = next(p for p in doc.paragraphs if "первая задача списка" in p.text)
    assert dash.text == "–\tпервая задача списка;"
    pPr = dash._element.find(qn("w:pPr"))
    ind = pPr.find(qn("w:ind"))
    assert ind.get(qn("w:left")) == "1276"
    assert ind.get(qn("w:hanging")) == "567"
    tabs = pPr.find(qn("w:tabs"))
    assert tabs is not None
    assert any(t.get(qn("w:pos")) == "1276" for t in tabs.findall(qn("w:tab")))


def test_load_title_fields_validates_coursework_options(tmp_path: Path):
    import pytest
    from tools.config import load_title_fields

    ok_yaml = tmp_path / "ok.yaml"
    ok_yaml.write_text(
        "body_start:\n  type: section\n  value: 2\n"
        "numbering: section\ndocument_mode: coursework\n",
        encoding="utf-8",
    )
    tf = load_title_fields(ok_yaml)
    assert tf.numbering == "section"
    assert tf.document_mode == "coursework"

    bad_mode = tmp_path / "bad_mode.yaml"
    bad_mode.write_text(
        "body_start:\n  type: section\n  value: 2\ndocument_mode: course_work\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="document_mode"):
        load_title_fields(bad_mode)

    bad_num = tmp_path / "bad_num.yaml"
    bad_num.write_text(
        "body_start:\n  type: section\n  value: 2\nnumbering: sections\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="numbering"):
        load_title_fields(bad_num)


def test_fit_figures_collect_uses_section_pagesetup_not_doc_pagesetup():
    from pathlib import Path
    import tools.fit_figures as ff

    src = Path(ff.__file__).read_text(encoding="utf-8")
    assert "doc.PageSetup" not in src
    assert "Sections(1).PageSetup" in src


def test_cloned_body_paragraph_strips_inherited_breaks_and_prooferr(tmp_path: Path):
    from docx.oxml import OxmlElement

    work, docx = _make_two_section_sample(tmp_path)
    doc = Document(str(docx))
    body_p = next(p for p in doc.paragraphs if "Старое введение" in p.text)
    r_br = OxmlElement("w:r")
    r_br.append(OxmlElement("w:br"))
    body_p._element.append(r_br)
    pe = OxmlElement("w:proofErr")
    pe.set(qn("w:type"), "spellStart")
    body_p._element.append(pe)
    doc.save(str(docx))

    md = work / "report.md"
    md.write_text("# 1 ПЕРВАЯ ГЛАВА\n\nПервый абзац.\n\nВторой абзац.\n", encoding="utf-8")
    replace_body(docx, md, _cw_tf(), work)

    out = Document(str(docx))
    p1 = next(p for p in out.paragraphs if p.text.strip() == "Первый абзац.")
    assert p1._element.findall(".//" + qn("w:br")) == []
    assert p1._element.findall(qn("w:proofErr")) == []


def test_continuation_paragraph_has_zero_indent_and_tnr_font():
    from tools.continue_tables import _continuation_paragraph

    p = _continuation_paragraph("1.1")
    pPr = p.find(qn("w:pPr"))
    ind = pPr.find(qn("w:ind"))
    assert ind is not None
    assert ind.get(qn("w:firstLine")) == "0"
    assert ind.get(qn("w:left")) == "0"
    rFonts = p.find(qn("w:r")).find(qn("w:rPr")).find(qn("w:rFonts"))
    assert rFonts is not None
    assert rFonts.get(qn("w:ascii")) == "Times New Roman"


def test_fit_figures_reserves_extra_height_for_multiline_captions():
    from tools.fit_figures import RESERVE_PT, _caption_reserve_pt

    assert _caption_reserve_pt("Рисунок 1.1 — Короткая подпись") == RESERVE_PT
    long_cap = "Рисунок 1.1 — Функциональное позиционирование веб-приложения «Речемер» («Дикторика»)"
    assert _caption_reserve_pt(long_cap) >= 44


def test_fit_figures_rolls_back_shrink_when_figure_stays_on_next_page(tmp_path: Path, monkeypatch):
    import tools.fit_figures as ff

    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text("# 1 ГЛАВА\n\nТекст.\n\n![Схема](screenshots/01-s1.png)\n", encoding="utf-8")
    replace_body(docx, md, _cw_tf(), work)

    wp_extent = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"

    def _get_cy() -> int:
        d = Document(str(docx))
        return int(d.paragraphs[-2]._element.find(".//" + wp_extent).get("cy"))

    orig_cy = _get_cy()
    monkeypatch.setattr(ff, "word_available", lambda: True)
    monkeypatch.setattr(ff, "_collect_fits", lambda _p: [{"n": "1.1", "cy": 1_500_000}])

    assert ff.fit_figures(docx) == 0
    assert _get_cy() == orig_cy


def test_fit_figures_keeps_shrink_when_figure_fits_on_previous_page(tmp_path: Path, monkeypatch):
    import tools.fit_figures as ff

    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text("# 1 ГЛАВА\n\nТекст.\n\n![Схема](screenshots/01-s1.png)\n", encoding="utf-8")
    replace_body(docx, md, _cw_tf(), work)

    wp_extent = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
    calls = {"n": 0}

    def _collect(_p):
        calls["n"] += 1
        return [{"n": "1.1", "cy": 1_500_000}] if calls["n"] == 1 else []

    monkeypatch.setattr(ff, "word_available", lambda: True)
    monkeypatch.setattr(ff, "_collect_fits", _collect)

    assert ff.fit_figures(docx) == 1
    d = Document(str(docx))
    cy = int(d.paragraphs[-2]._element.find(".//" + wp_extent).get("cy"))
    assert cy == 1_500_000


def test_contents_heading_has_outline_lvl_9_to_prevent_self_inclusion(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text("# 1 ПЕРВАЯ ГЛАВА\n\nТекст.\n", encoding="utf-8")
    replace_body(docx, md, _cw_tf(), work)

    doc = Document(str(docx))
    toc_h = next(p for p in doc.paragraphs if p.text.strip() == "СОДЕРЖАНИЕ")
    pPr = toc_h._element.find(qn("w:pPr"))
    ol = pPr.find(qn("w:outlineLvl")) if pPr is not None else None
    assert ol is not None and ol.get(qn("w:val")) == "9"
    ps = pPr.find(qn("w:pStyle")) if pPr is not None else None
    assert ps is None or ps.get(qn("w:val")) not in {"1", "Heading1"}


def test_continue_tables_caption_picks_nearest_match_and_uses_selection():
    from pathlib import Path
    import tools.continue_tables as ct

    assert ct._caption_n("Таблица 2.1 — Первая.\nАбзац.\nТаблица 2.2 — Вторая") == "2.2"
    src = Path(ct.__file__).read_text(encoding="utf-8")
    assert "Selection.Information" in src
    assert "View.Type = 3" in src


def test_continue_tables_applies_one_split_per_pass(tmp_path: Path, monkeypatch):
    import tools.continue_tables as ct

    p = tmp_path / "doc.docx"
    p.write_bytes(b"")
    seen_batches: list[list[dict]] = []
    calls = {"n": 0}

    def _collect(_p):
        calls["n"] += 1
        if calls["n"] == 1:
            return [{"ti": 1, "split_row": 2, "n": "2.1"}, {"ti": 2, "split_row": 3, "n": "2.2"}]
        if calls["n"] == 2:
            return [{"ti": 3, "split_row": 4, "n": "2.2"}]
        return []

    def _apply(_p, batch):
        seen_batches.append(batch)
        return len(batch)

    monkeypatch.setattr(ct, "word_available", lambda: True)
    monkeypatch.setattr(ct, "_collect_splits", _collect)
    monkeypatch.setattr(ct, "_apply_splits", _apply)

    assert ct.continue_tables(p) == 2
    assert [len(b) for b in seen_batches] == [1, 1]


def test_figure_and_caption_have_explicit_zero_indent(tmp_path: Path):
    work, docx = _make_two_section_sample(tmp_path)
    md = work / "report.md"
    md.write_text("# 1 ГЛАВА\n\nТекст.\n\n![Схема](screenshots/01-s1.png)\n", encoding="utf-8")
    replace_body(docx, md, _cw_tf(), work)

    doc = Document(str(docx))
    fig_p = next(p for p in doc.paragraphs if p._element.find(".//" + qn("w:drawing")) is not None and p._element.getnext() is not None and "Рисунок 1.1" in (p._element.getnext().xpath("string()") or ""))
    cap_el = fig_p._element.getnext()
    for el in (fig_p._element, cap_el):
        ind = el.find(qn("w:pPr")).find(qn("w:ind"))
        assert ind is not None
        assert ind.get(qn("w:firstLine")) == "0"
        assert ind.get(qn("w:left")) == "0"


def test_render_mermaid_passes_high_dpi_scale(tmp_path: Path):
    from tools.diagram import render_mermaid

    mmd = tmp_path / "d.mmd"
    mmd.write_text("flowchart LR\nA-->B\n", encoding="utf-8")
    png = tmp_path / "d.png"
    captured: list[str] = []

    def runner(cmd):
        captured.extend(cmd)
        png.write_bytes(b"\x89PNG")
        return 0

    render_mermaid(mmd, png, runner=runner)
    assert "-s" in captured
    assert int(captured[captured.index("-s") + 1]) >= 3


def test_cloned_listing_caption_strips_seq_fields(tmp_path: Path):
    from docx.oxml import OxmlElement

    work, docx = _make_two_section_sample(tmp_path)
    doc = Document(str(docx))
    # Inject a table caption prototype containing a Word SEQ fldSimple field
    cap_p = doc.add_paragraph("Таблица ")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), r" SEQ Таблица \* ARABIC ")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    cap_p._element.append(fld)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.cell(0, 0).text = "x"
    doc.save(str(docx))

    md = work / "report.md"
    md.write_text(
        "# 1 ГЛАВА\n\nТекст.\n\nЛистинг: Пример кода\n\n```php\n<?php echo 1;\n```\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    out = Document(str(docx))
    lst = next(p for p in out.paragraphs if "Листинг 1.1" in p.text)
    assert lst.text == "Листинг 1.1 — Пример кода"
    assert lst._element.findall(".//" + qn("w:fldSimple")) == []
    assert lst._element.findall(".//" + qn("w:fldChar")) == []


def test_ensure_toc_styles_updates_existing_lowercase_toc_styles_in_place():
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from tools.toc import ensure_toc_styles

    doc = Document()
    s1 = doc.styles.add_style("toc 1", WD_STYLE_TYPE.PARAGRAPH)
    s1._element.set(qn("w:styleId"), "11")
    s2 = doc.styles.add_style("toc 2", WD_STYLE_TYPE.PARAGRAPH)
    s2._element.set(qn("w:styleId"), "21")

    id1, id2 = ensure_toc_styles(doc, 9638)
    assert (id1, id2) == ("11", "21")
    for st, want_left in ((s1, "0"), (s2, "283")):
        assert st.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT
        ind = st._element.find(qn("w:pPr")).find(qn("w:ind"))
        assert ind.get(qn("w:firstLine")) == "0"
        assert ind.get(qn("w:left")) == want_left
        tab = st._element.find(qn("w:pPr")).find(qn("w:tabs")).find(qn("w:tab"))
        assert tab.get(qn("w:pos")) == "9638"


def test_coursework_appendix_allows_consecutive_figures_without_prose(tmp_path: Path):
    import json
    from PIL import Image

    work, docx = _make_two_section_sample(tmp_path)
    (work / "screenshots").mkdir(exist_ok=True)
    for name in ("a.png", "b.png"):
        Image.new("RGB", (200, 100), (240, 240, 240)).save(work / "screenshots" / name)
    (work / "screenshots" / "manifest.json").write_text(
        json.dumps([{"file": "a.png", "ok": True}, {"file": "b.png", "ok": True}]),
        encoding="utf-8",
    )
    md = work / "report.md"
    md.write_text(
        "# Приложение Б — Интерфейс\n\n"
        "![Экран 1](screenshots/a.png)\n\n"
        "![Экран 2](screenshots/b.png)\n",
        encoding="utf-8",
    )
    replace_body(docx, md, _cw_tf(), work)
    out = Document(str(docx))
    texts = [p.text for p in out.paragraphs]
    assert any("Рисунок Б.1 — Экран 1" in t for t in texts)
    assert any("Рисунок Б.2 — Экран 2" in t for t in texts)













