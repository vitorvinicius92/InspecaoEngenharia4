from __future__ import annotations

import os
import base64
import re
import shutil
import subprocess
import tempfile
from copy import deepcopy
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Iterable

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageOps

APP_DIR = Path(__file__).parent
TEMPLATE_CANDIDATES = [
    APP_DIR / 'template.docx',
    APP_DIR / 'Relatorio_Inspecao_TEMPLATE.docx',
]
DEFAULT_TEMPLATE_PATH = next((p for p in TEMPLATE_CANDIDATES if p.exists()), TEMPLATE_CANDIDATES[0])



def _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada=None):
    """Substitui texto em parágrafos mesmo quando o Word divide texto em runs."""
    if not paragraph.runs:
        return
    original = "".join(run.text for run in paragraph.runs)
    if not original:
        return

    new = original
    for old, val in replacements.items():
        new = new.replace(old, str(val))

    if n_contratada:
        new = re.sub(r"RI-MEC-\d{3}-\d{2}", str(n_contratada), new)

    if new != original:
        paragraph.runs[0].text = new
        for run in paragraph.runs[1:]:
            run.text = ""


def _replace_table_text_keep_style(table, replacements, n_contratada=None):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
            for nested_table in cell.tables:
                _replace_table_text_keep_style(nested_table, replacements, n_contratada)


def replace_everywhere_keep_template(doc, replacements, n_contratada=None):
    """Substitui no corpo, cabeçalho, rodapé e tabelas mantendo o template."""
    for paragraph in doc.paragraphs:
        _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
    for table in doc.tables:
        _replace_table_text_keep_style(table, replacements, n_contratada)

    for section in doc.sections:
        parts = [
            section.header, section.first_page_header, section.even_page_header,
            section.footer, section.first_page_footer, section.even_page_footer
        ]
        for part in parts:
            for paragraph in part.paragraphs:
                _replace_paragraph_text_keep_style(paragraph, replacements, n_contratada)
            for table in part.tables:
                _replace_table_text_keep_style(table, replacements, n_contratada)

# ==============================
# Utilitários de preservação DOCX
# ==============================

def _copy_rpr_from_first_run(paragraph: Paragraph):
    for r in paragraph.runs:
        if r._r.rPr is not None:
            return deepcopy(r._r.rPr)
    return None


def _clear_paragraph_runs_keep_ppr(paragraph: Paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        if child.tag != qn('w:pPr'):
            p.remove(child)


def set_paragraph_text_keep_format(paragraph: Paragraph, text: str, copy_run_format: bool = True) -> None:
    """Substitui o texto preservando pPr, estilo, recuos, outlineLvl e espaçamentos do template."""
    rpr = _copy_rpr_from_first_run(paragraph) if copy_run_format else None
    _clear_paragraph_runs_keep_ppr(paragraph)

    parts = str(text).split('\n')
    for i, part in enumerate(parts):
        if i > 0:
            br = paragraph.add_run()
            br.add_break()
        if part:
            run = paragraph.add_run(part)
            if rpr is not None:
                run._r.insert(0, deepcopy(rpr))


def set_cell_text_keep_format(cell, text: str) -> None:
    """Atualiza uma célula sem mexer na geometria/tabela do template."""
    paragraph = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    set_paragraph_text_keep_format(paragraph, text)
    # Remove parágrafos extras deixados por cell.text antigo, se houver.
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)


def iter_unique_cells(table):
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            key = id(cell._tc)
            if key not in seen:
                seen.add(key)
                yield cell


def find_paragraph(doc: Document, contains: str) -> Paragraph | None:
    for p in doc.paragraphs:
        if contains in p.text:
            return p
    return None


def paragraph_after(paragraph: Paragraph, skip_empty: bool = False) -> Paragraph | None:
    el = paragraph._element.getnext()
    while el is not None:
        if el.tag == qn('w:p'):
            p = Paragraph(el, paragraph._parent)
            if not skip_empty or p.text.strip():
                return p
        el = el.getnext()
    return None


def insert_paragraph_after(paragraph: Paragraph, source_paragraph: Paragraph | None = None) -> Paragraph:
    new_p = OxmlElement('w:p')
    if source_paragraph is not None and source_paragraph._p.pPr is not None:
        new_p.append(deepcopy(source_paragraph._p.pPr))
    paragraph._p.addnext(new_p)
    return Paragraph(new_p, paragraph._parent)


def copy_paragraph_after(paragraph: Paragraph, source_paragraph: Paragraph) -> Paragraph:
    new_el = deepcopy(source_paragraph._p)
    paragraph._p.addnext(new_el)
    return Paragraph(new_el, paragraph._parent)


def make_field_update_on_open(doc: Document) -> None:
    settings = doc.settings._element
    update = settings.find(qn('w:updateFields'))
    if update is None:
        update = OxmlElement('w:updateFields')
        settings.append(update)
    update.set(qn('w:val'), 'true')


def format_date_br(d: date | str) -> str:
    if hasattr(d, 'strftime'):
        return d.strftime('%d/%m/%Y')
    return str(d)


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[^A-Za-z0-9._-]+', '_', name.strip())
    return name or 'relatorio_inspecao'



def iter_xml_text_nodes(element):
    """
    Itera nós de texto do Word sem usar XPath com prefixo w:.
    Evita erro: Undefined namespace prefix.
    """
    if element is None:
        return []
    return list(element.iter(qn("w:t")))


def iter_xml_sdt_nodes(element):
    """
    Itera blocos SDT/TOC do Word sem usar XPath com prefixo w:.
    """
    if element is None:
        return []
    return list(element.iter(qn("w:sdt")))


def get_xml_text(element) -> str:
    return "".join([(node.text or "") for node in iter_xml_text_nodes(element)])

def replace_text_in_all_docx_parts(doc: Document, replacements: dict, n_contratada: str | None = None) -> None:
    """
    Substitui textos em todos os XML parts do DOCX:
    corpo, cabeçalhos, rodapés, tabelas e campos.
    Versão sem XPath com prefixo w: para evitar erro de namespace.
    """
    pattern = re.compile(r"RI-MEC-\d{3}-\d{2}", flags=re.IGNORECASE)

    for part in doc.part.package.parts:
        element = getattr(part, "element", None)
        if element is None:
            continue

        for t in iter_xml_text_nodes(element):
            if not t.text:
                continue

            txt = t.text
            for old, new in replacements.items():
                txt = txt.replace(str(old), str(new))

            if n_contratada:
                txt = pattern.sub(str(n_contratada), txt)

            t.text = txt

def build_static_toc_paragraph(text: str, page: str = "", level: int = 1):
    """
    Cria uma linha estática de sumário com tabulação pontilhada.
    Evita depender da atualização manual do Word/LibreOffice.
    """
    p = OxmlElement('w:p')

    pPr = OxmlElement('w:pPr')
    pStyle = OxmlElement('w:pStyle')
    pStyle.set(qn('w:val'), 'Sumrio2' if level == 2 else 'Sumrio1')
    pPr.append(pStyle)

    tabs = OxmlElement('w:tabs')
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:leader'), 'dot')
    tab.set(qn('w:pos'), '8630')
    tabs.append(tab)
    pPr.append(tabs)
    p.append(pPr)

    r1 = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    b = OxmlElement('w:b')
    rPr.append(b)
    r1.append(rPr)
    t1 = OxmlElement('w:t')
    t1.text = text
    r1.append(t1)
    p.append(r1)

    if page:
        rtab = OxmlElement('w:r')
        tab_el = OxmlElement('w:tab')
        rtab.append(tab_el)
        p.append(rtab)

        r2 = OxmlElement('w:r')
        t2 = OxmlElement('w:t')
        t2.text = str(page)
        r2.append(t2)
        p.append(r2)

    return p


def rebuild_static_toc(doc: Document, situacoes: list[dict]) -> None:
    """
    Recria o sumário com os títulos atuais das situações.
    Versão sem XPath com prefixo w: para evitar erro de namespace.
    """
    total_fotos = sum(len(s.get("fotos") or []) for s in situacoes)
    conclusion_page = 4 + max(0, (total_fotos - 1) // 2)

    items = [
        ("1. IDENTIFICAÇÃO", "3", 1),
        ("2. OBJETIVO", "3", 1),
        ("3. ESCOPO DA INSPEÇÃO", "3", 1),
        ("4. REGISTRO DAS NÃO CONFORMIDADES", "3", 1),
    ]

    for i, sit in enumerate(situacoes, start=1):
        titulo = (sit.get("titulo") or f"Situação {i:02d}").strip()
        page = str(3 + max(0, (i - 1) // 2))
        items.append((f"   Situação {i:02d} – {titulo}", page, 2))

    items.extend([
        ("5. ANÁLISE TÉCNICA GERAL", str(conclusion_page), 1),
        ("6. CONCLUSÃO", str(conclusion_page), 1),
    ])

    body = doc._element.body

    # Procura o bloco de sumário existente.
    for sdt in list(iter_xml_sdt_nodes(body)):
        text = get_xml_text(sdt)
        if "Sumário" in text or "Sumario" in text:
            parent = sdt.getparent()
            idx = parent.index(sdt)

            p_title = OxmlElement("w:p")
            pPr = OxmlElement("w:pPr")
            pStyle = OxmlElement("w:pStyle")
            pStyle.set(qn("w:val"), "CabealhodoSumrio")
            pPr.append(pStyle)
            p_title.append(pPr)

            r = OxmlElement("w:r")
            t = OxmlElement("w:t")
            t.text = "Sumário"
            r.append(t)
            p_title.append(r)

            parent.insert(idx, p_title)
            idx += 1

            for text_item, page, level in items:
                parent.insert(idx, build_static_toc_paragraph(text_item, page, level))
                idx += 1

            parent.remove(sdt)
            return

    # Caso o template não esteja com SDT de sumário, cria no início da página 2 quando possível.
    # Fallback simples: adiciona no começo do corpo após a primeira quebra de página.
    p_title = doc.add_paragraph("Sumário")
    for text_item, page, level in items:
        p = doc.add_paragraph()
        run = p.add_run(f"{text_item} ........................................ {page}")
        if level == 1:
            run.bold = True

def set_text_style(paragraph: Paragraph, bold: bool | None = None, italic: bool | None = None, size_pt: float | None = None) -> None:
    for run in paragraph.runs:
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
        if size_pt is not None:
            run.font.size = Pt(size_pt)


def apply_professional_spacing(doc: Document) -> None:
    """
    Ajusta espaçamentos gerais do corpo do relatório, mantendo o template.
    """
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue

        pf = p.paragraph_format
        pf.line_spacing = 1.08

        if re.match(r'^[1-6]\.\s+', text):
            pf.space_before = Pt(10)
            pf.space_after = Pt(5)
            set_text_style(p, bold=True, size_pt=11)
        elif text.startswith('Situação') or text.startswith('Registros Fotográficos'):
            pf.space_before = Pt(8)
            pf.space_after = Pt(4)
            set_text_style(p, bold=True, size_pt=10)
        elif text.startswith('Foto '):
            pf.space_before = Pt(2)
            pf.space_after = Pt(8)
            set_text_style(p, italic=True, size_pt=9)
        else:
            pf.space_before = Pt(0)
            pf.space_after = Pt(6)
            set_text_style(p, size_pt=10.5)


# ==============================
# Preenchimento do template
# ==============================

def fill_header(doc: Document, dados: dict) -> None:
    """
    Preenche os cabeçalhos do template sem recriar a formatação.
    Corrige Nº Contratada, Nº Vale, Rev., Classificação, Projeto e título superior.
    """
    header_parts = []
    for section in doc.sections:
        header_parts.extend([section.header, section.first_page_header, section.even_page_header])

    for header in header_parts:
        for table in header.tables:
            for cell in iter_unique_cells(table):
                txt = cell.text or ""

                if "CLASSIFICAÇÃO" in txt:
                    set_cell_text_keep_format(cell, "CLASSIFICAÇÃO\n" + str(dados.get("classificacao", "")))

                elif "Nº VALE" in txt:
                    set_cell_text_keep_format(cell, "Nº VALE\n" + str(dados.get("n_vale") or "-"))

                elif "Nº (CONTRATADA)" in txt or "CONTRATADA" in txt:
                    set_cell_text_keep_format(cell, "Nº (CONTRATADA)\n" + str(dados.get("n_contratada") or "-"))

                elif "REV." in txt:
                    set_cell_text_keep_format(cell, "REV.\n" + str(dados.get("rev", "0")))

                elif "RELÁTORI" in txt or "RELATÓRIO INSPEÇÃO ENGENHARIA/QUALIDADE" in txt:
                    linhas = [
                        str(dados.get("fase_projeto", "")),
                        str(dados.get("area_projeto", "")),
                        str(dados.get("sub_area", "")),
                        str(dados.get("nome_projeto", "")),
                    ]
                    if dados.get("pep_ls"):
                        linhas.append(str(dados.get("pep_ls")))
                    linhas.append("RELATÓRIO INSPEÇÃO ENGENHARIA/QUALIDADE")
                    set_cell_text_keep_format(cell, "\n".join([l for l in linhas if l]))

                elif (
                    "EXTRATORES DE METAL" in txt
                    or "PROJETO E SE" in txt
                    or "EXTRATOR" in txt
                    or "SISTEMA" in txt
                    or "PROJETO FERRO" in txt
                ):
                    set_cell_text_keep_format(cell, str(dados.get("titulo_cabecalho", "")))

def fill_revision_table(doc: Document, dados: dict) -> None:
    if not doc.tables:
        return
    table = doc.tables[0]
    if len(table.rows) < 5:
        return
    row = table.rows[4]
    # Índices conforme a tabela original, mantendo mesclas do Word.
    values = {
        0: dados['rev'],
        1: dados['te'],
        2: dados['desc_rev'],
        5: dados['por'],
        6: dados['ver'],
        7: dados['apr'],
        8: dados['aut'],
        9: dados['data_rev'],
    }
    written = set()
    for idx, val in values.items():
        if idx < len(row.cells):
            cell = row.cells[idx]
            key = id(cell._tc)
            if key not in written:
                set_cell_text_keep_format(cell, val)
                written.add(key)


def calculate_photo_width_cm(image_bytes: bytes, max_width_cm: float = 12.4, max_height_cm: float = 12.2) -> float:
    """
    Define largura estética no relatório, sem deixar a foto gigante.
    """
    try:
        img = Image.open(BytesIO(image_bytes))
        w_px, h_px = img.size
        if not w_px or not h_px:
            return max_width_cm

        ratio = w_px / h_px

        # Retrato alto: reduz largura para não ocupar uma página inteira.
        if ratio < 0.72:
            return 8.0

        # Retrato moderado.
        if ratio < 0.95:
            return 9.2

        # Quadrada.
        if ratio < 1.15:
            return 10.4

        # Paisagem.
        return max_width_cm
    except Exception:
        return max_width_cm


def add_photo_after(doc: Document, after_paragraph: Paragraph, image_bytes: bytes, caption: str, width_cm: float | None = None) -> Paragraph:
    p_img = insert_paragraph_after(after_paragraph)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)

    run = p_img.add_run()
    final_width = width_cm if width_cm else calculate_photo_width_cm(image_bytes)
    run.add_picture(BytesIO(image_bytes), width=Cm(final_width))

    p_cap = insert_paragraph_after(p_img)
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)

    r = p_cap.add_run(caption)
    r.italic = True
    r.font.size = Pt(9)
    return p_cap


def image_to_png_bytes(uploaded_file) -> bytes:
    """
    Lê a imagem de forma segura no Streamlit.
    Corrige casos em que a foto não aparecia por ponteiro de arquivo no final.
    Também aplica rotação EXIF de fotos tiradas no celular.
    """
    try:
        uploaded_file.seek(0)
    except Exception:
        pass

    if hasattr(uploaded_file, 'getvalue'):
        raw = uploaded_file.getvalue()
    else:
        raw = uploaded_file.read()

    img = Image.open(BytesIO(raw))
    img = ImageOps.exif_transpose(img).convert('RGB')

    # Reduz resolução antes de inserir no DOCX para evitar arquivo pesado.
    max_px = 1800
    w, h = img.size
    scale = min(1.0, max_px / max(w, h))
    if scale < 1.0:
        img = img.resize((int(w * scale), int(h * scale)))

    out = BytesIO()
    img.save(out, format='PNG', optimize=True)
    return out.getvalue()


def fill_body(doc: Document, dados: dict, situacoes: list[dict]) -> None:
    # 1. Identificação
    p_ident = find_paragraph(doc, 'Data:')
    if p_ident:
        set_paragraph_text_keep_format(
            p_ident,
            f"Data: {dados['data_inspecao']}\nTipo de Atividade: {dados['tipo_atividade']}\nÁrea: {dados['area_inspecao']}"
        )

    p_obj_h = find_paragraph(doc, '2. OBJETIVO')
    p_obj = paragraph_after(p_obj_h, skip_empty=True) if p_obj_h else None
    if p_obj:
        set_paragraph_text_keep_format(p_obj, dados['objetivo'])

    p_esc_h = find_paragraph(doc, '3. ESCOPO DA INSPEÇÃO')
    p_esc = paragraph_after(p_esc_h, skip_empty=True) if p_esc_h else None
    if p_esc:
        set_paragraph_text_keep_format(p_esc, dados['escopo'])

    # Situações: usa o par título e o par detalhe existentes como molde.
    p_nc_h = find_paragraph(doc, '4. REGISTRO DAS NÃO CONFORMIDADES')
    if not p_nc_h:
        return
    p_sit_template = paragraph_after(p_nc_h, skip_empty=True)
    p_det_template = paragraph_after(p_sit_template, skip_empty=True) if p_sit_template else None
    if not p_sit_template or not p_det_template:
        return

    current = p_det_template
    for i, sit in enumerate(situacoes, start=1):
        titulo = sit.get('titulo') or f'Situação {i:02d}'
        title_text = f" Situação {i:02d} – {titulo}"
        detalhe_descricao = (sit.get('descricao') or '').strip()
        detalhe_impacto = (sit.get('impacto') or '').strip()
        detalhe_recomendacao = (sit.get('recomendacao') or '').strip()
        detail_text = (
            f"Descrição Técnica: {detalhe_descricao}\n"
            f"Impacto: {detalhe_impacto}\n"
            f"Recomendação: {detalhe_recomendacao}\n"
        )

        if i == 1:
            p_sit = p_sit_template
            p_det = p_det_template
            set_paragraph_text_keep_format(p_sit, title_text)
            set_text_style(p_sit, bold=True, size_pt=10)
            p_sit.paragraph_format.space_before = Pt(8)
            p_sit.paragraph_format.space_after = Pt(4)
            set_paragraph_text_keep_format(p_det, detail_text)
            p_det.paragraph_format.space_after = Pt(6)
            current = p_det
        else:
            p_sit = copy_paragraph_after(current, p_sit_template)
            set_paragraph_text_keep_format(p_sit, title_text)
            set_text_style(p_sit, bold=True, size_pt=10)
            p_sit.paragraph_format.space_before = Pt(8)
            p_sit.paragraph_format.space_after = Pt(4)
            p_det = copy_paragraph_after(p_sit, p_det_template)
            set_paragraph_text_keep_format(p_det, detail_text)
            p_det.paragraph_format.space_after = Pt(6)
            current = p_det

        fotos = sit.get('fotos') or []
        captions = sit.get('captions') or []
        if fotos:
            # Pequeno título de fotos usando a mesma base de parágrafo do template.
            p_foto_titulo = insert_paragraph_after(current, source_paragraph=p_sit_template)
            set_paragraph_text_keep_format(p_foto_titulo, f" Registros Fotográficos – Situação {i:02d}")
            current = p_foto_titulo
            for j, f in enumerate(fotos, start=1):
                caption = captions[j-1] if j-1 < len(captions) and captions[j-1].strip() else f"Foto {j} – Situação {i:02d}"
                try:
                    img_bytes = image_to_png_bytes(f)
                    current = add_photo_after(doc, current, img_bytes, caption)
                except Exception as e:
                    p_err = insert_paragraph_after(current)
                    set_paragraph_text_keep_format(p_err, f"[Falha ao inserir foto {j}: {e}]")
                    current = p_err

    p_ana_h = find_paragraph(doc, '5. ANÁLISE TÉCNICA GERAL')
    p_ana = paragraph_after(p_ana_h, skip_empty=True) if p_ana_h else None
    if p_ana:
        set_paragraph_text_keep_format(p_ana, dados['analise'])

    p_conc_h = find_paragraph(doc, '6. CONCLUSÃO')
    p_conc = paragraph_after(p_conc_h, skip_empty=True) if p_conc_h else None
    if p_conc:
        set_paragraph_text_keep_format(p_conc, dados['conclusao'])


def build_docx(template_path: Path, dados: dict, situacoes: list[dict], out_dir: Path) -> Path:
    doc = Document(str(template_path))

    fill_header(doc, dados)
    fill_revision_table(doc, dados)
    fill_body(doc, dados, situacoes)

    # Recria o sumário com as situações atuais.
    rebuild_static_toc(doc, situacoes)

    # Ajusta espaçamentos do corpo para acabamento mais profissional.
    apply_professional_spacing(doc)

    # Garante substituição global do Nº Contratada, inclusive em headers e campos do template.
    n_contratada_final = str(dados.get('n_contratada') or '').strip()
    replace_text_in_all_docx_parts(
        doc,
        {
            'RI-MEC-001-26': n_contratada_final,
            'RI-MEC-002-26': n_contratada_final,
            'RI-MEC-003-26': n_contratada_final,
            'RI-MEC-004-26': n_contratada_final,
            'RI-MEC-005-26': n_contratada_final,
        },
        n_contratada=n_contratada_final,
    )

    make_field_update_on_open(doc)

    filename = sanitize_filename(n_contratada_final or 'relatorio_inspecao') + '.docx'
    out_path = out_dir / filename
    doc.save(out_path)
    return out_path


# ==============================
# Conversão PDF
# ==============================

def find_libreoffice() -> str | None:
    candidates = [
        shutil.which('libreoffice'),
        shutil.which('soffice'),
        '/usr/bin/libreoffice',
        '/usr/bin/soffice',
    ]
    for c in candidates:
        if c and Path(c).exists():
            return c
    return None


def convert_to_pdf(docx_path: Path, out_dir: Path) -> tuple[Path | None, str | None]:
    soffice = find_libreoffice()
    if not soffice:
        return None, 'LibreOffice não encontrado no ambiente. O DOCX foi gerado; para PDF, publique com packages.txt contendo libreoffice.'
    env = os.environ.copy()
    env['HOME'] = str(out_dir)
    profile = out_dir / 'lo-profile'
    cmd = [
        soffice,
        f'-env:UserInstallation=file://{profile}',
        '--headless',
        '--convert-to',
        'pdf',
        '--outdir',
        str(out_dir),
        str(docx_path),
    ]
    try:
        res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=120, env=env)
    except Exception as e:
        return None, f'Erro ao converter para PDF: {e}'
    pdf_path = out_dir / (docx_path.stem + '.pdf')
    if pdf_path.exists() and pdf_path.stat().st_size > 0:
        return pdf_path, None
    return None, f'Falha ao converter para PDF. Saída: {res.stdout} {res.stderr}'



# ==============================
# Interface Streamlit - UI PRO
# ==============================

LOGO_PATH = APP_DIR / "plangecon_logo.png"


TITULOS_SUPERIOR_DIREITO = [
    "SIST. AUTOMÁTICOS DE SPRINKLERS (SDACI) SE-GEIPSS0023",
    "SISTEMA DE DESPOEIRAMENTO TLO SE-GIMCN1484",
    "PROJETO FERRO CARAJÁS S11D N1031-01",
    "ADEQUAÇÃO DA 5 BRITAGEM PARA PROCESSAMENTO COMPACTO SE-GEIPSS-0114",
    "PROJETO DE FERRO CARAJÁS S11D",
    "EXTRATORES DE METAL S11D N7033-F4",
    "REPOTENCIAMENTO DOS TAMBORES TCLD SE-GEIPSS-0012",
    "SISTEMA ANTI-RASGO PARA CORREIAS TRANSPORTADORAS SE-GIMCN1614",
    "INST PROT CHAPEU CHINES VEICULO/PESSOA SE-GIMCN2109",
    "PROJETO DE PREVENÇÃO DE RISCO E FATALIDADES SE-KS-2025/000",
    "SISTEMA MONITORAMENTO DANOS NAS CORREIAS SE-GIMCN1614",
    "PROJETO FERRO CARAJAS S11D N1030-01",
    "ÁGUAS DE SERVIÇO DA USINA S11D SE-GEIPSS-0060",
    "PLATAFORMA DE INSPEÇÃO DA PORTARIA SERRA SUL SE-KS-2025/0026",
    "CHUTES PARA MATERIAL ARGILOSO OVERLAND SE-KS-2024/0019",
    "MEDIÇAO VOLUMETRICA MSR SE-KS-2025/0010",
    "AMPLIAÇÃO DO COI PARA O ANEXO B SE-KS-2024/0065",
    "OFICINA DE PNEUS E CALDEIRARIA SE-GIMCN1212",
    "REDE ELÉTRICA DAS ESCAVADEIRAS - C17 SE-GEIPSS0099",
    "AQUISIÇÃO DRIVE ROTATION OFICINA DE PNEUS SE-GIMCN1212",
    "PROJETO SAP BSM V SE-KS-2025-0020",
    "ADEQUAÇÃO PLANTAS DE BRITAGEM SEMI-MOVEL DO OVERLAND SE-KS-2024-0056",
    "ADEQUAÇÃO DA OFICINA DE EQ MÓVEIS SE-GEIPSS0039",
]

PROJETOS_OPCOES = [
    "C023553 - ADEQ. CT-1085KS-01/CAB. MÓVEL TR1085KS01",
    "C012392 - SIST. AUTOMÁTICOS DE SPRINKLERS (SDACI)",
    "C020894 - SISTEMA DE DESPOEIRAMENTO TLO",
    "C016557 - MELHORIAS ALIMENTADORES AL2012KS01 A 06",
    "C016598 - ADEQ. DA 5 BRITAGEM PARA PROC. COMPACTO",
    "C018199 - ELIMINAÇÃO DE ANDAIMES NAS ÁREAS",
    "C020254 - AQUISIÇÃO DE EXTRATORES DE METAIS",
    "C020976 - ADEQUAÇÃO HOPPER 51",
    "C016931 - REPOTENCIAMENTO DOS TAMBORES TCLD",
    "C028100 - SISTEMA ANTI-RASGO",
    "C005126 - INST PROTECAO CHAPEU CHINES VEICULO_PESSOA",
    "C005126 - PROJETO DE PREVENÇÃO DE RISCO E FATALIDADE",
    "C018040 - ADEQ. FREIOS EQPS TRUCKLESS E OVERLAND - MSR SISTEMA 04",
    "C014462 - SISTEMA DE DESÁGUE DA MINA",
    "C016570 - SUBSTITUIÇÃO SDACIs DAS SALAS ELÉTRICAS",
    "C012387 - ÁGUAS DE SERVIÇO",
    "C016607.13 - LS 2025-22 DIQUE DE INSPEÇÃO VEICULAR",
    "C014461 - CHUTE PARA MATERIAL ARGILOSO OVERLAND",
    "CC2180156 - MEDIÇÃO DE VOLUME PARA MOEGAS DOS TRUCKLESS EM SERRA SUL",
    "G001621.01.06.02 - AMPLIAÇÃO DO COI",
    "C025612 - AQUISIÇÃO DRIVE ROTATION OFICINA DE PNEUS",
    "C023204 - REDE ELÉTRICA DAS ESCAVADEIRAS - C17",
    "C025494 - REPOTENCIAMENTO DOS TAMBORES DO OVERLAND",
    "C25086 - EXPANSÃO DA PILHA DE ESTERIL SERRA SUL",
    "PEP R003681.2.4 - PROJETO SAP BSM V",
    "C025638 - PLANTAS MÓVEIS",
    "C016594 - AUTOMAÇÃO DAS CABEÇAS MÓVEIS",
    "C018032 - ADEQUAÇÃO DA OFICINA DE EQ MÓVEIS",
]

FASES_PROJETO = ["PROJETO PRELIMINAR", "PROJETO BÁSICO", "PROJETO DETALHADO"]

ENGENHEIROS_DISCIPLINAS = {
    "VITOR MAIA": "MECÂNICA",
    "PEDRO HENRIQUE": "MECÂNICA",
    "JEAN CARLO": "MECÂNICA",
    "WALDEMIR CEI": "MECÂNICA",
    "PEDRO JOSE": "ELÉTRICA",
    "ALESSANDRO SOUSA": "AUTOMAÇÃO",
}

def option_with_manual(label, options, default_index=0, key=None):
    lista = list(options) + ["OUTRO / DIGITAR MANUALMENTE"]
    escolha = st.selectbox(label, lista, index=default_index, key=f"{key}_select" if key else None)
    if escolha == "OUTRO / DIGITAR MANUALMENTE":
        return st.text_input(f"{label} - digitar manualmente", value="", key=f"{key}_manual" if key else None)
    return escolha


def _img_b64(path: Path) -> str:
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("utf-8")


def inject_css():
    st.markdown("""
    <style>
        :root{
            --navy:#0B253D;
            --navy2:#123A5A;
            --blue:#1D5F8F;
            --cyan:#EAF4FB;
            --line:#D8E3EC;
            --text:#1E2633;
            --muted:#687789;
            --green:#008C61;
            --yellow:#F4C542;
            --white:#FFFFFF;
            --danger:#B83232;
        }

        .stApp{
            background:
              radial-gradient(circle at 12% 10%, rgba(0,140,97,.09), transparent 28%),
              radial-gradient(circle at 85% 8%, rgba(244,197,66,.14), transparent 26%),
              linear-gradient(180deg,#F4F8FB 0%, #EEF3F7 100%);
            color:var(--text);
        }

        .block-container{
            max-width:1280px;
            padding-top:1.1rem;
            padding-bottom:3rem;
        }

        header[data-testid="stHeader"]{
            background:rgba(244,248,251,.75);
            backdrop-filter: blur(10px);
        }

        section[data-testid="stSidebar"]{
            background:linear-gradient(180deg,#0B253D 0%,#123A5A 100%);
            border-right:1px solid rgba(255,255,255,.08);
        }

        section[data-testid="stSidebar"] *{
            color:#fff;
        }

        section[data-testid="stSidebar"] .stAlert{
            background:rgba(255,255,255,.08);
            border:1px solid rgba(255,255,255,.13);
            color:#fff;
        }

        .pro-hero{
            background:
                linear-gradient(135deg,rgba(11,37,61,.98) 0%,rgba(18,58,90,.98) 55%,rgba(29,95,143,.98) 100%);
            border-radius:24px;
            padding:30px;
            box-shadow:0 18px 40px rgba(11,37,61,.20);
            border:1px solid rgba(255,255,255,.12);
            overflow:hidden;
            position:relative;
            margin-bottom:20px;
        }

        .pro-hero:before{
            content:"";
            position:absolute;
            width:430px;
            height:430px;
            border-radius:50%;
            background:radial-gradient(circle,rgba(244,197,66,.22),transparent 65%);
            right:-160px;
            top:-220px;
        }

        .hero-content{
            display:flex;
            justify-content:space-between;
            gap:24px;
            align-items:center;
            position:relative;
            z-index:1;
        }

        .brand-box{
            background:#fff;
            border-radius:18px;
            padding:14px 18px;
            min-width:240px;
            text-align:center;
            box-shadow:0 14px 28px rgba(0,0,0,.18);
        }

        .eyebrow{
            display:inline-flex;
            align-items:center;
            gap:8px;
            background:rgba(255,255,255,.10);
            border:1px solid rgba(255,255,255,.16);
            color:#DFF3FF;
            padding:7px 12px;
            border-radius:999px;
            font-size:.82rem;
            font-weight:700;
            letter-spacing:.04em;
            text-transform:uppercase;
            margin-bottom:14px;
        }

        .hero-title{
            color:white;
            font-size:2.25rem;
            line-height:1.05;
            font-weight:900;
            letter-spacing:-.03em;
            margin:0;
        }

        .hero-subtitle{
            color:rgba(255,255,255,.82);
            font-size:1.02rem;
            margin-top:12px;
            max-width:760px;
        }

        .hero-tags{
            display:flex;
            gap:10px;
            flex-wrap:wrap;
            margin-top:18px;
        }

        .hero-tag{
            background:rgba(255,255,255,.12);
            border:1px solid rgba(255,255,255,.14);
            color:#fff;
            padding:8px 12px;
            border-radius:12px;
            font-weight:700;
            font-size:.88rem;
        }

        .metric-grid{
            display:grid;
            grid-template-columns:repeat(4,minmax(0,1fr));
            gap:14px;
            margin:18px 0 20px 0;
        }

        .metric-card{
            background:rgba(255,255,255,.88);
            border:1px solid var(--line);
            border-radius:18px;
            padding:16px;
            box-shadow:0 8px 22px rgba(11,37,61,.07);
        }

        .metric-label{
            color:var(--muted);
            font-weight:800;
            text-transform:uppercase;
            font-size:.76rem;
            letter-spacing:.04em;
        }

        .metric-value{
            color:var(--navy);
            font-weight:900;
            font-size:1.2rem;
            margin-top:5px;
        }

        .metric-foot{
            color:var(--green);
            font-size:.78rem;
            font-weight:800;
            margin-top:4px;
        }

        .form-card{
            background:#fff;
            border:1px solid var(--line);
            border-radius:22px;
            padding:22px;
            box-shadow:0 10px 28px rgba(11,37,61,.08);
            margin:16px 0;
        }

        .section-head{
            display:flex;
            align-items:flex-start;
            gap:13px;
            margin-bottom:18px;
            border-bottom:1px solid #EDF2F6;
            padding-bottom:14px;
        }

        .section-icon{
            width:44px;
            height:44px;
            background:linear-gradient(135deg,var(--navy),var(--blue));
            border-radius:14px;
            color:#fff;
            display:flex;
            align-items:center;
            justify-content:center;
            font-size:1.25rem;
            box-shadow:0 8px 18px rgba(18,58,90,.20);
            flex-shrink:0;
        }

        .section-title{
            color:var(--navy);
            font-weight:900;
            font-size:1.35rem;
            margin:0;
            letter-spacing:-.02em;
        }

        .section-desc{
            color:var(--muted);
            font-size:.94rem;
            margin-top:3px;
        }

        .divider-title{
            color:var(--navy2);
            font-size:.94rem;
            font-weight:900;
            text-transform:uppercase;
            letter-spacing:.06em;
            margin:18px 0 10px 0;
            padding-left:10px;
            border-left:4px solid var(--green);
        }

        .situation-box{
            background:linear-gradient(180deg,#FFFFFF 0%,#F8FBFD 100%);
            border:1px solid #D7E3EC;
            border-radius:18px;
            padding:16px;
            margin-bottom:14px;
            box-shadow:0 8px 20px rgba(11,37,61,.05);
        }

        .situation-title{
            display:flex;
            align-items:center;
            justify-content:space-between;
            gap:10px;
            margin-bottom:8px;
        }

        .situation-pill{
            background:#EAF4FB;
            color:#123A5A;
            border:1px solid #D8E3EC;
            border-radius:999px;
            padding:6px 11px;
            font-weight:900;
            font-size:.83rem;
        }

        .callout{
            background:linear-gradient(135deg,#FFF8DC 0%,#FFFFFF 100%);
            border:1px solid #F2D675;
            border-left:5px solid var(--yellow);
            border-radius:16px;
            padding:14px 16px;
            color:#5A4A12;
            font-weight:650;
            margin:12px 0 16px 0;
        }

        .generate-panel{
            background:linear-gradient(135deg,#0B253D 0%,#123A5A 100%);
            color:#fff;
            border-radius:22px;
            padding:24px;
            box-shadow:0 18px 35px rgba(11,37,61,.22);
            margin-top:14px;
        }

        .generate-panel h3{
            color:#fff;
            margin:0 0 8px 0;
            font-size:1.45rem;
            font-weight:900;
        }

        .generate-panel p{
            color:rgba(255,255,255,.78);
            margin:0;
        }

        div[data-baseweb="tab-list"]{
            gap:10px;
            background:rgba(255,255,255,.58);
            padding:10px;
            border:1px solid #DCE7EF;
            border-radius:18px;
            box-shadow:0 6px 18px rgba(11,37,61,.05);
        }

        button[data-baseweb="tab"]{
            border-radius:14px !important;
            padding:10px 18px !important;
            background:#FFFFFF !important;
            border:1px solid #D8E3EC !important;
            color:#123A5A !important;
            font-weight:800 !important;
        }

        button[data-baseweb="tab"][aria-selected="true"]{
            background:linear-gradient(135deg,#0B253D,#1D5F8F) !important;
            color:#FFFFFF !important;
            border-color:#0B253D !important;
            box-shadow:0 8px 18px rgba(11,37,61,.18);
        }

        div.stButton > button{
            border-radius:14px;
            border:1px solid #0B253D;
            background:linear-gradient(135deg,#0B253D,#1D5F8F);
            color:#fff;
            font-weight:900;
            padding:.75rem 1.2rem;
            box-shadow:0 8px 18px rgba(11,37,61,.18);
        }

        div.stDownloadButton > button{
            border-radius:14px;
            font-weight:900;
            padding:.75rem 1.2rem;
            background:#008C61;
            color:#fff;
            border:1px solid #008C61;
        }

        input, textarea, [data-baseweb="select"]{
            border-radius:14px !important;
        }

        div[data-testid="stFileUploader"]{
            background:#F7FBFD;
            border:1px dashed #AFC6D8;
            border-radius:18px;
            padding:10px;
        }

        .stAlert{
            border-radius:16px;
        }

        @media(max-width:900px){
            .hero-content{align-items:flex-start;}
            .brand-box{min-width:100%;max-width:100%;}
            .hero-title{font-size:1.55rem;}
            .metric-grid{grid-template-columns:1fr;}
            .form-card{padding:16px;}
            .block-container{padding-left:1rem;padding-right:1rem;}
        }

        /* ===== Correções mobile e legibilidade ===== */
        .hero-left{
            flex:1 1 0;
            min-width:0;
        }

        .hero-title{
            color:#FFFFFF !important;
            overflow-wrap:normal !important;
            word-break:normal !important;
            hyphens:none !important;
            text-shadow:0 2px 12px rgba(0,0,0,.18);
        }

        div[data-testid="stWidgetLabel"] p,
        label,
        .stTextInput label,
        .stTextArea label,
        .stSelectbox label,
        .stDateInput label,
        .stNumberInput label,
        .stFileUploader label{
            color:#102A43 !important;
            font-weight:800 !important;
            opacity:1 !important;
        }

        .stTextInput input,
        .stTextArea textarea,
        .stDateInput input,
        .stNumberInput input,
        div[data-baseweb="input"] input,
        textarea{
            background:#FFFFFF !important;
            color:#102A43 !important;
            border:1.5px solid #C9D8E4 !important;
        }

        div[data-baseweb="select"] > div{
            background:#FFFFFF !important;
            color:#102A43 !important;
            border:1.5px solid #C9D8E4 !important;
        }

        div[data-testid="stFileUploader"]{
            background:#FFFFFF !important;
            border:1.5px dashed #9EB6C8 !important;
        }

        div[data-testid="stFileUploader"] *{
            color:#102A43 !important;
        }

        @media(max-width:900px){
            .block-container{
                padding-left:.85rem !important;
                padding-right:.85rem !important;
                padding-top:.6rem !important;
            }

            .pro-hero{
                padding:18px 16px !important;
                border-radius:18px !important;
                margin-left:0 !important;
                margin-right:0 !important;
                overflow:hidden !important;
            }

            .hero-content{
                display:flex !important;
                flex-direction:column-reverse !important;
                align-items:stretch !important;
                gap:16px !important;
            }

            .hero-left{
                width:100% !important;
                min-width:100% !important;
            }

            .brand-box{
                width:100% !important;
                max-width:100% !important;
                min-width:0 !important;
                padding:10px 12px !important;
                border-radius:16px !important;
                box-sizing:border-box !important;
            }

            .brand-box img{
                max-width:230px !important;
                width:80% !important;
                height:auto !important;
                display:block !important;
                margin:0 auto !important;
            }

            .eyebrow{
                display:flex !important;
                width:100% !important;
                box-sizing:border-box !important;
                justify-content:center !important;
                text-align:center !important;
                white-space:normal !important;
                line-height:1.35 !important;
                font-size:.72rem !important;
                padding:7px 10px !important;
                margin-bottom:12px !important;
                border-radius:14px !important;
            }

            .hero-title{
                font-size:1.62rem !important;
                line-height:1.15 !important;
                letter-spacing:-.02em !important;
                text-align:center !important;
                max-width:100% !important;
                white-space:normal !important;
            }

            .hero-tags{
                display:grid !important;
                grid-template-columns:1fr 1fr !important;
                gap:8px !important;
                margin-top:16px !important;
            }

            .hero-tag{
                text-align:center !important;
                font-size:.78rem !important;
                padding:9px 8px !important;
                border-radius:12px !important;
            }

            .form-card{
                padding:15px !important;
                border-radius:18px !important;
            }

            .section-head{
                gap:10px !important;
            }

            .section-icon{
                width:38px !important;
                height:38px !important;
                border-radius:12px !important;
            }

            .section-title{
                font-size:1.12rem !important;
            }

            .section-desc{
                font-size:.84rem !important;
            }

            div[data-baseweb="tab-list"]{
                overflow-x:auto !important;
                flex-wrap:nowrap !important;
                padding:8px !important;
            }

            button[data-baseweb="tab"]{
                white-space:nowrap !important;
                padding:8px 12px !important;
                font-size:.85rem !important;
            }
        }

    </style>
    """, unsafe_allow_html=True)


def render_hero():
    logo_b64 = _img_b64(LOGO_PATH)
    if logo_b64:
        logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="width:100%; max-width:245px; height:auto;" />'
    else:
        logo_html = '<div style="font-weight:900;color:#0B253D;font-size:1.6rem;">PLANGECON</div>'

    st.markdown(f"""
    <div class="pro-hero">
        <div class="hero-content">
            <div class="hero-left">
                <div class="eyebrow">⚙️ Sistema técnico · Engenharia / Qualidade</div>
                <h1 class="hero-title">Relatório de Engenharia</h1>
                <div class="hero-tags">
                    <div class="hero-tag">⚙️ Engenharia</div>
                    <div class="hero-tag">📐 Projetos</div>
                    <div class="hero-tag">🛠️ Inspeção</div>
                    <div class="hero-tag">📋 Qualidade</div>
                </div>
            </div>
            <div class="brand-box">{logo_html}</div>
        </div>
    </div>
    """, unsafe_allow_html=True)


def metric_cards(qtd_situacoes:int, n_contratada:str, rev:str, classificacao:str):
    st.markdown(f"""
    <div class="metric-grid">
        <div class="metric-card">
            <div class="metric-label">Documento</div>
            <div class="metric-value">{n_contratada or '-'}</div>
            <div class="metric-foot">Numeração contratada</div>
        </div>
        <div class="metric-card">
            <div class="metric-label">Revisão</div>
            <div class="metric-value">Rev. {rev or '0'}</div>
            <div class="metric-foot">Controle documental</div>
        </div>
        <div class="metric-card">
            <div class="metric-label">Situações</div>
            <div class="metric-value">{qtd_situacoes}</div>
            <div class="metric-foot">Ocorrências registradas</div>
        </div>
        <div class="metric-card">
            <div class="metric-label">Classificação</div>
            <div class="metric-value">{classificacao}</div>
            <div class="metric-foot">Uso controlado</div>
        </div>
    </div>
    """, unsafe_allow_html=True)


def open_card(icon:str, title:str, desc:str):
    st.markdown(f"""
    <div class="form-card">
        <div class="section-head">
            <div class="section-icon">{icon}</div>
            <div>
                <div class="section-title">{title}</div>
                <div class="section-desc">{desc}</div>
            </div>
        </div>
    """, unsafe_allow_html=True)


def close_card():
    st.markdown("</div>", unsafe_allow_html=True)


def small_title(text):
    st.markdown(f'<div class="divider-title">{text}</div>', unsafe_allow_html=True)


st.set_page_config(page_title='Relatório de Inspeção · Plangecon', page_icon='⚙️', layout='wide')
inject_css()
render_hero()

with st.sidebar:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), use_container_width=True)
    st.markdown("### Painel do app")
    st.info("Sistema de relatório técnico com layout corporativo e geração automática de documentos.")
    st.markdown("**Fluxo de uso**")
    st.markdown("1. Dados do relatório\n2. Situações e fotos\n3. Gerar DOCX/PDF")
    st.divider()
    uploaded_template = st.file_uploader('Trocar template .docx', type=['docx'], accept_multiple_files=False)
    st.caption('Opcional. Se não enviar outro, o app usa o template.docx do GitHub.')
    st.divider()
    st.success("Layout Pro Plangecon ativo.")
    st.caption("Campos suspensos adicionados: título, projeto, fase e engenheiro.")

template_path = DEFAULT_TEMPLATE_PATH
if uploaded_template is not None:
    tmp_tpl_dir = Path(tempfile.mkdtemp())
    template_path = tmp_tpl_dir / 'template_usuario.docx'
    template_path.write_bytes(uploaded_template.getvalue())

if not Path(template_path).exists():
    st.error('Template não encontrado. Suba o arquivo template.docx na mesma tela onde está o app.py no GitHub.')
    st.stop()

# Valores iniciais usados também nos cards
default_n_contratada = 'RI-MEC-002-26'
default_rev = '0'
default_classificacao = 'INTERNO'

aba1, aba2, aba3 = st.tabs(['📋 Dados do relatório', '📸 Situações e fotos', '🚀 Gerar documento'])

# Variáveis padrão para cards antes do preenchimento
qtd = 1
n_contratada = default_n_contratada
rev = default_rev
classificacao = default_classificacao

with aba1:
    open_card("📋", "Dados principais do relatório", "Campos do cabeçalho e identificação documental. O template original continua sendo preservado.")
    small_title("Cabeçalho do documento")

    c1, c2, c3 = st.columns(3)
    with c1:
        titulo_cabecalho = option_with_manual('Título superior direito', TITULOS_SUPERIOR_DIREITO, default_index=5, key='titulo_superior')
        classificacao = st.selectbox('Classificação', ['INTERNO', 'CONFIDENCIAL', 'PÚBLICO'], index=0)
        n_vale = st.text_input('Nº Vale', value='-')
    with c2:
        n_contratada = st.text_input('Nº Contratada', value=default_n_contratada)
        rev = st.text_input('Revisão', value=default_rev)
        fase_projeto = st.selectbox('Fase do projeto', FASES_PROJETO, index=2, key='fase_projeto_select')
    with c3:
        area_projeto = st.text_input('Área', value='COMPLEXO S11D')
        sub_area = st.text_input('Sub-área', value='USINA DE BENEFICIMENTO - PATIO DE REGULARIZAÇÃO')
        nome_projeto = option_with_manual('Projeto', PROJETOS_OPCOES, default_index=6, key='projeto')

    pep_ls = st.text_input('PEP / LS', value='PEP C020254 LS 27-2024')

    small_title("Controle de revisão")
    r1, r2, r3, r4 = st.columns(4)
    with r1:
        te = st.text_input('TE', value='C')
        desc_rev = st.text_input('Descrição', value='PARA CONHECIMENTO')
    with r2:
        por = st.text_input('Por', value='JT')
        ver = st.text_input('Ver.', value='VM')
    with r3:
        apr = st.text_input('Apr.', value='TR')
        aut = st.text_input('Aut.', value='WC')
    with r4:
        data_rev = st.text_input('Data', value=date.today().strftime('%d/%m/%Y'))

    small_title("Responsável técnico")
    e1, e2 = st.columns(2)
    with e1:
        engenheiro_responsavel = st.selectbox(
            'Engenheiro',
            list(ENGENHEIROS_DISCIPLINAS.keys()) + ['OUTRO / DIGITAR MANUALMENTE'],
            index=0,
            key='engenheiro_responsavel'
        )
        if engenheiro_responsavel == 'OUTRO / DIGITAR MANUALMENTE':
            engenheiro_responsavel = st.text_input('Nome do engenheiro', value='', key='engenheiro_manual')
    with e2:
        disciplina_padrao = ENGENHEIROS_DISCIPLINAS.get(engenheiro_responsavel, 'MECÂNICA')
        disciplina_opcoes = ['MECÂNICA', 'ELÉTRICA', 'AUTOMAÇÃO', 'CIVIL', 'QUALIDADE', 'OUTRA']
        disciplina_index = disciplina_opcoes.index(disciplina_padrao) if disciplina_padrao in disciplina_opcoes else 0
        disciplina_responsavel = st.selectbox('Disciplina', disciplina_opcoes, index=disciplina_index, key='disciplina_responsavel')
        if disciplina_responsavel == 'OUTRA':
            disciplina_responsavel = st.text_input('Disciplina - digitar manualmente', value='', key='disciplina_manual')

    small_title("Conteúdo técnico")
    i1, i2, i3 = st.columns(3)
    with i1:
        data_inspecao = st.date_input('Data da inspeção', value=date.today())
    with i2:
        tipo_atividade = st.text_input('Tipo de Atividade', value='Inspeção Técnica de Montagem')
    with i3:
        area_inspecao = st.text_input('Área da inspeção', value='Estrutura / Fixação Mecânica')

    objetivo = st.text_area(
        '2. Objetivo',
        value='Realizar verificação técnica dos elementos de fixação e condições de montagem da sobrebase e do conjunto do mancal do tambor, com foco na conformidade com o projeto e identificação de possíveis interferências construtivas.',
        height=110
    )
    escopo = st.text_area(
        '3. Escopo da inspeção',
        value='Parafusos da sobrebase\nParafusos do mancal do tambor\nCondições de montagem\nConservação das superfícies',
        height=110
    )
    analise = st.text_area(
        '5. Análise técnica geral',
        value='Foram identificadas inconsistências relevantes entre o material e o projeto, impactando a confiabilidade da montagem e exigindo validação da engenharia.',
        height=110
    )
    conclusao = st.text_area(
        '6. Conclusão',
        value='O sistema apresenta não conformidades críticas, sendo necessária validação técnica antes da continuidade da montagem.',
        height=110
    )
    close_card()

with aba2:
    open_card("📸", "Registro das situações", "Cadastre as ocorrências, impactos, recomendações e evidências fotográficas por situação.")
    st.markdown('<div class="callout">Dica: use uma situação por interferência, desvio, melhoria ou não conformidade. As fotos ficam vinculadas à situação correspondente.</div>', unsafe_allow_html=True)

    qtd = int(st.number_input('Quantidade de situações', min_value=1, max_value=20, value=1, step=1))
    situacoes = []

    for i in range(1, qtd + 1):
        st.markdown(f'<div class="situation-box"><div class="situation-title"><div class="situation-pill">Situação {i:02d}</div></div>', unsafe_allow_html=True)
        titulo = st.text_input(f'Título da situação {i:02d}', value='Incompatibilidade de Rosca Parcial (Sobrebase)' if i == 1 else '', key=f'titulo_{i}')

        c1, c2 = st.columns(2)
        with c1:
            descricao = st.text_area(f'Descrição técnica {i:02d}', value='', height=95, key=f'desc_{i}')
            impacto = st.text_area(f'Impacto {i:02d}', value='', height=95, key=f'impacto_{i}')
        with c2:
            recomendacao = st.text_area(f'Recomendação {i:02d}', value='', height=95, key=f'rec_{i}')
            fotos = st.file_uploader(f'Fotos da situação {i:02d}', type=['png', 'jpg', 'jpeg', 'webp'], accept_multiple_files=True, key=f'fotos_{i}')

        captions = []
        if fotos:
            st.caption('Legendas das fotos')
            for j, f in enumerate(fotos, start=1):
                captions.append(st.text_input(f'Legenda da foto {j} - Situação {i:02d}', value=f'Foto {j} – Situação {i:02d}', key=f'cap_{i}_{j}'))

        situacoes.append({'titulo': titulo, 'descricao': descricao, 'impacto': impacto, 'recomendacao': recomendacao, 'fotos': fotos or [], 'captions': captions})
        st.markdown('</div>', unsafe_allow_html=True)

    close_card()

with aba3:
    metric_cards(qtd, n_contratada, rev, classificacao)

    dados = {
        'titulo_cabecalho': titulo_cabecalho,
        'classificacao': classificacao,
        'n_vale': n_vale,
        'n_contratada': n_contratada,
        'rev': rev,
        'fase_projeto': fase_projeto,
        'area_projeto': area_projeto,
        'sub_area': sub_area,
        'nome_projeto': nome_projeto,
        'pep_ls': pep_ls,
        'te': te,
        'desc_rev': desc_rev,
        'por': por,
        'ver': ver,
        'apr': apr,
        'aut': aut,
        'data_rev': data_rev,
        'engenheiro_responsavel': engenheiro_responsavel,
        'disciplina_responsavel': disciplina_responsavel,
        'data_inspecao': format_date_br(data_inspecao),
        'tipo_atividade': tipo_atividade,
        'area_inspecao': area_inspecao,
        'objetivo': objetivo,
        'escopo': escopo,
        'analise': analise,
        'conclusao': conclusao,
    }

    st.markdown("""
    <div class="generate-panel">
        <h3>🚀 Gerar relatório final</h3>
        <p>O app gera o relatório com sumário atualizado, número do documento corrigido, fotos redimensionadas e acabamento profissional.</p>
    </div>
    """, unsafe_allow_html=True)

    st.write("")

    if st.button('Gerar relatório DOCX/PDF', type='primary', use_container_width=True):
        with st.spinner('Gerando relatório...'):
            with tempfile.TemporaryDirectory() as tmp:
                out_dir = Path(tmp)
                try:
                    docx_path = build_docx(Path(template_path), dados, situacoes, out_dir)
                    pdf_path, pdf_err = convert_to_pdf(docx_path, out_dir)

                    st.success('DOCX gerado com sucesso.')
                    st.download_button(
                        '⬇️ Baixar DOCX',
                        data=docx_path.read_bytes(),
                        file_name=docx_path.name,
                        mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                        use_container_width=True
                    )

                    if pdf_path:
                        st.success('PDF gerado com sucesso.')
                        st.download_button(
                            '⬇️ Baixar PDF',
                            data=pdf_path.read_bytes(),
                            file_name=pdf_path.name,
                            mime='application/pdf',
                            use_container_width=True
                        )
                    else:
                        st.warning(pdf_err)

                except Exception as e:
                    st.error(f'Erro ao gerar relatório: {e}')
