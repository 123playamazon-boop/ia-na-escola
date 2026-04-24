#!/usr/bin/env python3
"""
Gera o Guia de Fontes de Financiamento para BNCC Computação e IA na Escola.
Material comercial B2G para entrega a prefeitos, secretários e gestores públicos.
"""
import os
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement

# ---------- CORES ----------
AZUL = RGBColor(0x0B, 0x3D, 0x91)
AZUL_CLARO = RGBColor(0x1D, 0x4E, 0xD8)
VERDE = RGBColor(0x0F, 0x9D, 0x58)
LARANJA = RGBColor(0xEA, 0x58, 0x0C)
CINZA_TEXTO = RGBColor(0x1F, 0x29, 0x37)
CINZA_MEDIO = RGBColor(0x4B, 0x55, 0x63)
CINZA_CLARO = RGBColor(0x9C, 0xA3, 0xAF)
PRETO = RGBColor(0x0A, 0x0F, 0x1C)

# ---------- HELPERS ----------
def set_cell_shading(cell, color_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tc_pr.append(shd)

def set_cell_borders(cell, color='CCCCCC', size='4'):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement('w:tcBorders')
    for side in ['top', 'left', 'bottom', 'right']:
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), size)
        b.set(qn('w:color'), color)
        borders.append(b)
    tc_pr.append(borders)

def add_page_break(doc):
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)

def h1(doc, text, color=AZUL):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(22)
    r.font.bold = True
    r.font.color.rgb = color
    return p

def h2(doc, text, color=AZUL):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = color
    return p

def h3(doc, text, color=AZUL_CLARO):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = color
    return p

def eyebrow(doc, text, color=LARANJA):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text.upper())
    r.font.name = 'Calibri'
    r.font.size = Pt(9)
    r.font.bold = True
    r.font.color.rgb = color
    # Espaçamento de letras ampliado
    rPr = r._element.get_or_add_rPr()
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:val'), '40')
    rPr.append(spacing)

def body(doc, text, size=11, color=CINZA_TEXTO, bold=False, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    if align:
        p.alignment = align
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(size)
    r.font.color.rgb = color
    if bold:
        r.font.bold = True
    return p

def body_mixed(doc, parts, size=11, color=CINZA_TEXTO):
    """parts: lista de (texto, bold)"""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    for text, is_bold in parts:
        r = p.add_run(text)
        r.font.name = 'Calibri'
        r.font.size = Pt(size)
        r.font.color.rgb = color
        r.font.bold = bool(is_bold)
    return p

def bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    # Clear any existing runs and add new
    for run in p.runs:
        run.text = ''
    r = p.add_run(text)
    r.font.name = 'Calibri'
    r.font.size = Pt(11)
    r.font.color.rgb = CINZA_TEXTO
    return p

def callout_box(doc, title, text, title_color=AZUL, bg_hex='F0F9FF', border_hex='BFDBFE'):
    """Caixa destacada tipo 'alerta' ou 'dica'"""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Cm(16)
    set_cell_shading(cell, bg_hex)
    set_cell_borders(cell, color=border_hex, size='6')
    # limpa parágrafo padrão
    cell.paragraphs[0].text = ''
    # título
    p1 = cell.paragraphs[0]
    p1.paragraph_format.space_after = Pt(4)
    r1 = p1.add_run(title)
    r1.font.name = 'Calibri'
    r1.font.size = Pt(11)
    r1.font.bold = True
    r1.font.color.rgb = title_color
    # corpo
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run(text)
    r2.font.name = 'Calibri'
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = CINZA_TEXTO

    # margem interna via celPr
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement('w:tcMar')
    for side, val in [('top','120'),('left','180'),('bottom','120'),('right','180')]:
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), val)
        m.set(qn('w:type'), 'dxa')
        mar.append(m)
    tcPr.append(mar)

    # pequeno espaço após
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return tbl

def key_value_table(doc, rows, col_widths_cm=(5.5, 10.5)):
    """Tabela de 2 colunas chave/valor (estilo ficha)."""
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.autofit = False
    for i, (key, val) in enumerate(rows):
        c0, c1 = tbl.rows[i].cells
        c0.width = Cm(col_widths_cm[0])
        c1.width = Cm(col_widths_cm[1])
        for c in (c0, c1):
            set_cell_borders(c, color='E5E7EB', size='4')
            set_cell_shading(c, 'FFFFFF' if i % 2 == 0 else 'F9FAFB')
            # margens
            tcPr = c._tc.get_or_add_tcPr()
            mar = OxmlElement('w:tcMar')
            for side, v in [('top','80'),('left','140'),('bottom','80'),('right','140')]:
                m = OxmlElement(f'w:{side}')
                m.set(qn('w:w'), v)
                m.set(qn('w:type'), 'dxa')
                mar.append(m)
            tcPr.append(mar)
        # key
        c0.paragraphs[0].text = ''
        r0 = c0.paragraphs[0].add_run(key)
        r0.font.name = 'Calibri'
        r0.font.size = Pt(10.5)
        r0.font.bold = True
        r0.font.color.rgb = CINZA_MEDIO
        # val
        c1.paragraphs[0].text = ''
        r1 = c1.paragraphs[0].add_run(val)
        r1.font.name = 'Calibri'
        r1.font.size = Pt(10.5)
        r1.font.color.rgb = CINZA_TEXTO
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return tbl

def comparison_table(doc, headers, data):
    """Tabela tipo matriz — cabeçalho azul com texto branco."""
    cols = len(headers)
    tbl = doc.add_table(rows=len(data)+1, cols=cols)
    tbl.autofit = False
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # header
    for i, h in enumerate(headers):
        c = tbl.rows[0].cells[i]
        set_cell_shading(c, '0B3D91')
        set_cell_borders(c, color='0B3D91', size='6')
        c.paragraphs[0].text = ''
        r = c.paragraphs[0].add_run(h)
        r.font.name = 'Calibri'
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        # margin
        tcPr = c._tc.get_or_add_tcPr()
        mar = OxmlElement('w:tcMar')
        for side, v in [('top','100'),('left','120'),('bottom','100'),('right','120')]:
            m = OxmlElement(f'w:{side}'); m.set(qn('w:w'), v); m.set(qn('w:type'), 'dxa'); mar.append(m)
        tcPr.append(mar)

    # rows
    for ri, row in enumerate(data):
        is_alt = ri % 2 == 1
        for ci, val in enumerate(row):
            c = tbl.rows[ri+1].cells[ci]
            set_cell_shading(c, 'F1F5F9' if is_alt else 'FFFFFF')
            set_cell_borders(c, color='E5E7EB', size='4')
            c.paragraphs[0].text = ''
            r = c.paragraphs[0].add_run(val)
            r.font.name = 'Calibri'
            r.font.size = Pt(9.5)
            r.font.color.rgb = CINZA_TEXTO
            if ci == 0:
                r.font.bold = True
            tcPr = c._tc.get_or_add_tcPr()
            mar = OxmlElement('w:tcMar')
            for side, v in [('top','80'),('left','100'),('bottom','80'),('right','100')]:
                m = OxmlElement(f'w:{side}'); m.set(qn('w:w'), v); m.set(qn('w:type'), 'dxa'); mar.append(m)
            tcPr.append(mar)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return tbl


# ================================================================
# DOCUMENTO
# ================================================================
doc = Document()

# Margens
for section in doc.sections:
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(2.4)
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)

# Fonte padrão
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)
style.font.color.rgb = CINZA_TEXTO

# ================================================================
# CAPA
# ================================================================
# topo — selo
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(60)
p.paragraph_format.space_after = Pt(20)
r = p.add_run('GUIA TÉCNICO — IA NA ESCOLA')
r.font.name = 'Calibri'
r.font.size = Pt(10)
r.font.bold = True
r.font.color.rgb = LARANJA
rPr = r._element.get_or_add_rPr()
sp = OxmlElement('w:spacing'); sp.set(qn('w:val'), '60'); rPr.append(sp)

# título grande
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(10)
r = p.add_run('Fontes de Financiamento para\na BNCC Computação e o Ensino de Inteligência Artificial na Escola Pública')
r.font.name = 'Calibri'
r.font.size = Pt(26)
r.font.bold = True
r.font.color.rgb = AZUL

# subtítulo
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(40)
r = p.add_run('Estudo técnico com as principais fontes federais, estaduais e municipais disponíveis para prefeituras e secretarias brasileiras implementarem o ensino de Computação e IA na educação básica — com prazo de obrigatoriedade em 2026.')
r.font.name = 'Calibri'
r.font.size = Pt(13)
r.font.color.rgb = CINZA_MEDIO
r.italic = True

# barrinha colorida
p = doc.add_paragraph()
tbl = doc.add_table(rows=1, cols=1)
tbl.autofit = False
cell = tbl.cell(0, 0)
cell.width = Cm(16)
set_cell_shading(cell, '0B3D91')
# altura fixa baixa
tr = tbl.rows[0]
trPr = tr._tr.get_or_add_trPr()
h = OxmlElement('w:trHeight'); h.set(qn('w:val'), '60'); h.set(qn('w:hRule'), 'exact'); trPr.append(h)
cell.paragraphs[0].text = ''

# metadados da capa
doc.add_paragraph().paragraph_format.space_after = Pt(20)
eyebrow(doc, 'Preparado por')
body(doc, 'IA na Escola — Inteligência Artificial para a Educação Pública Brasileira', size=12, color=AZUL, bold=True)
eyebrow(doc, 'Público-alvo')
body(doc, 'Prefeitos, Secretários Municipais e Estaduais de Educação, Diretores de Escolas Públicas, Assessorias Legislativas e equipes técnicas.', size=11)
eyebrow(doc, 'Data de referência')
body(doc, 'Abril de 2026 · Fontes oficiais citadas ao final.', size=11)

# aviso regulatório
doc.add_paragraph().paragraph_format.space_after = Pt(14)
callout_box(
    doc,
    '⚠ Prazo regulatório — Resolução CNE/CEB nº 2/2025',
    'A implementação da BNCC Computação em todas as redes de ensino é obrigatória a partir do ano letivo de 2026. Redes que não se adequarem podem ter repasses do FUNDEB reduzidos. Este guia mapeia todas as fontes legítimas que sua secretaria pode combinar para cumprir a obrigatoriedade.',
    title_color=RGBColor(0x7F, 0x1D, 0x1D),
    bg_hex='FEF2F2',
    border_hex='FCA5A5'
)

add_page_break(doc)

# ================================================================
# RESUMO EXECUTIVO
# ================================================================
eyebrow(doc, 'Capítulo 1')
h1(doc, 'Resumo executivo')

body_mixed(doc, [
    ('A rede pública brasileira tem, em 2025, mais de ', False),
    ('R$ 380 bilhões', True),
    (' circulando em fontes públicas voltadas diretamente à educação básica — entre FUNDEB (R$ 325,5 bi), Salário-Educação (R$ 35,5 bi), PDDE, PAR, emendas parlamentares e fundos específicos de infraestrutura. Para um programa de ensino de Inteligência Artificial como o IA na Escola, o desafio não é a falta de recursos: é o ', False),
    ('encaixe técnico-jurídico', True),
    (' do projeto em pelo menos uma das fontes elegíveis.', False),
])
body(doc, 'Este guia mapeia as dez principais fontes de financiamento que podem custear, total ou parcialmente, um programa de Computação e IA para a rede pública — com marco legal, valores em 2025–2026, usos permitidos, restrições e o caminho prático que sua secretaria precisa percorrer para acessar cada uma.')

h3(doc, 'Como usar este documento')
bullet(doc, 'Comece pela tabela-resumo da página seguinte — ela mostra, numa linha, qual fonte cobre o quê.')
bullet(doc, 'Para as três fontes que sua rede já utiliza, vá direto ao capítulo correspondente e veja o enquadramento do programa.')
bullet(doc, 'Use o checklist final (Capítulo 12) para preparar a documentação de adesão ou licitação.')

h3(doc, 'As três vias mais rápidas')
body_mixed(doc, [
    ('1. ', True),
    ('FUNDEB (VAAF e VAAR)', True),
    (' — a mais direta e de maior volume. O art. 70 da LDB já autoriza compra de tecnologia educacional, e a complementação VAAR está condicionada ao cumprimento da BNCC Computação a partir de 2026.', False),
])
body_mixed(doc, [
    ('2. ', True),
    ('PDDE Educação Conectada', True),
    (' — recurso federal direto na conta da escola, voltado a conectividade e recursos educacionais digitais. Permite a contratação de plataformas educacionais e dispositivos eletrônicos.', False),
])
body_mixed(doc, [
    ('3. ', True),
    ('Emendas parlamentares', True),
    (' — 932 emendas individuais na LOA 2026 direcionáveis para educação; educação básica cresceu 24,1% em relação a 2025, com R$ 2,3 bi destinados a educação e cultura.', False),
])

callout_box(
    doc,
    '💡 Dica de enquadramento',
    'Um programa completo como o IA na Escola (currículo + plataforma + formação) normalmente é montado combinando três rubricas: FUNDEB cobre o currículo impresso e a formação continuada; PDDE Educação Conectada cobre a plataforma e conectividade; emendas parlamentares ou Salário-Educação cobrem a expansão. Assim o município constrói uma base financeira sustentável, não dependente de fonte única.',
    title_color=AZUL,
    bg_hex='EEF4FF',
    border_hex='BFDBFE'
)

add_page_break(doc)

# ================================================================
# TABELA-RESUMO
# ================================================================
eyebrow(doc, 'Capítulo 2')
h1(doc, 'Tabela-resumo: qual fonte banca o quê')
body(doc, 'Visão sintética de cada fonte pública disponível em 2025–2026 para programas de educação digital e IA na rede básica.')

comparison_table(
    doc,
    headers=['Fonte', 'Volume 2025/26', 'Cobre currículo?', 'Cobre plataforma?', 'Cobre formação?', 'Esfera'],
    data=[
        ['FUNDEB', 'R$ 325,5 bi', 'Sim', 'Sim', 'Sim', 'Federal/Mun./Est.'],
        ['Salário-Educação', 'R$ 35,5 bi', 'Sim', 'Sim', 'Não (vedado pessoal)', 'Federal/Mun./Est.'],
        ['PDDE Básico', 'R$ 2 bi+', 'Parcial', 'Parcial', 'Não', 'Federal → escola'],
        ['PDDE Ed. Conectada', 'R$ 800 mi+', 'Não', 'Sim', 'Não', 'Federal → escola'],
        ['Política Ed. Digital (Lei 14.533)', 'FUST/Funttel', 'Sim', 'Sim', 'Sim', 'Federal'],
        ['PBIA 2024–2028', 'R$ 23 bi (4 anos)', 'Parcial', 'Sim', 'Sim', 'Federal'],
        ['Emendas parlamentares', 'R$ 2,3 bi (educ. 2026)', 'Sim', 'Sim', 'Sim', 'Federal'],
        ['BNDES FIIS', 'R$ 20 bi (crédito)', 'Não', 'Sim', 'Não', 'Federal (crédito)'],
        ['Criança Alfabetizada', 'R$ 3 bi (4 anos)', 'Parcial', 'Parcial', 'Sim', 'Federal → Est./Mun.'],
        ['LOA Municipal própria', 'Varia', 'Sim', 'Sim', 'Sim', 'Municipal'],
    ]
)

body(doc, 'Os volumes indicados são totais nacionais — cada município recebe uma fração proporcional a seu número de alunos e, em alguns casos, indicadores de desempenho.', size=10, color=CINZA_CLARO)

add_page_break(doc)

# ================================================================
# CAPÍTULO 3: FUNDEB
# ================================================================
eyebrow(doc, 'Capítulo 3 — Fonte prioritária')
h1(doc, 'FUNDEB')
h3(doc, 'Fundo de Manutenção e Desenvolvimento da Educação Básica e de Valorização dos Profissionais da Educação', color=CINZA_MEDIO)

key_value_table(doc, [
    ('Marco legal', 'EC 108/2020 · Lei 14.113/2020 · LDB art. 70 e 71'),
    ('Administração', 'FNDE (federal) · Secretarias estaduais e municipais (execução)'),
    ('Volume 2025', 'R$ 325,5 bilhões — +R$ 19,8 bi vs. 2024'),
    ('Complementação federal', 'R$ 5,38 bi em 2025 (VAAF, VAAT e VAAR)'),
    ('Base de cálculo', 'Nº de matrículas por etapa × fatores de ponderação'),
    ('Prazo de execução', 'Exercício anual (com possibilidade de restos a pagar)'),
])

h2(doc, 'O que pode ser pago com FUNDEB')
body_mixed(doc, [
    ('O ', False),
    ('art. 70 da LDB', True),
    (' define as ações de Manutenção e Desenvolvimento do Ensino (MDE) que podem ser custeadas com recursos do Fundo. Entre elas está, expressamente, ', False),
    ('"aquisição, manutenção, construção e conservação de instalações e equipamentos necessários ao ensino"', True),
    (' e ', False),
    ('"uso e manutenção de bens e serviços vinculados ao ensino"', True),
    (' — o que abrange tecnologia educacional.', False),
])

h3(doc, 'Usos permitidos para um programa de IA na Escola')
bullet(doc, 'Aquisição de currículos pedagógicos impressos e digitais (material didático para alunos e professores).')
bullet(doc, 'Contratação de plataformas educacionais digitais (modalidade SaaS / assinatura anual).')
bullet(doc, 'Aquisição ou atualização de equipamentos de informática (tablets, notebooks, laboratórios).')
bullet(doc, 'Formação continuada de professores (dentro dos 40% reservados a não-pagamento de pessoal).')
bullet(doc, 'Implementação de laboratórios de robótica e realidade virtual em sala de aula.')

h3(doc, 'Restrições importantes')
bullet(doc, 'Mínimo de 70% para remuneração dos profissionais da educação (Lei 14.113/2020, art. 26).')
bullet(doc, 'Até 30% restantes podem ser aplicados nas demais ações de MDE — incluindo tecnologia educacional.')
bullet(doc, 'Recursos devem ser usados dentro do exercício financeiro ou inscritos em restos a pagar.')

h2(doc, 'VAAR — o gatilho da BNCC Computação')
callout_box(
    doc,
    '⚠ Importante',
    'O Valor Aluno Ano Resultados (VAAR) é uma parcela da complementação federal do FUNDEB condicionada ao cumprimento de metas de aprendizagem e implementação da BNCC. A partir de 2026, com a BNCC Computação tornada obrigatória (Resolução CNE/CEB nº 2/2025), municípios que não implementarem o ensino de Computação podem ter sua complementação VAAR reduzida ou bloqueada — reduzindo o repasse total do FUNDEB para o município.',
    title_color=RGBColor(0x7F, 0x1D, 0x1D),
    bg_hex='FEF2F2',
    border_hex='FCA5A5'
)

h2(doc, 'Como acessar')
body(doc, '1. Os recursos do FUNDEB já caem automaticamente na conta do município em 12 parcelas anuais — não é preciso "solicitar". O que o município precisa é destinar, dentro do seu plano de aplicação, uma rubrica para a implementação da BNCC Computação.')
body(doc, '2. A contratação do programa (IA na Escola ou equivalente) é feita via licitação pública ou por adesão a ata de registro de preços existente. Para programas com metodologia exclusiva, cabe a modalidade de inexigibilidade de licitação (Lei 14.133/2021, art. 74), com justificativa técnica.')
body(doc, '3. A execução deve ser registrada no SIOPE (Sistema de Informações sobre Orçamentos Públicos em Educação) com a natureza de despesa correta — tipicamente 3.3.90.39 (Outros Serviços de Terceiros – PJ) ou 4.4.90.52 (Equipamento e Material Permanente).')

add_page_break(doc)

# ================================================================
# CAPÍTULO 4: PDDE
# ================================================================
eyebrow(doc, 'Capítulo 4 — Recurso direto para a escola')
h1(doc, 'PDDE — Programa Dinheiro Direto na Escola')

key_value_table(doc, [
    ('Marco legal', 'Lei 11.947/2009 · Resoluções FNDE'),
    ('Administração', 'FNDE — repasse direto à Unidade Executora (UEx) da escola'),
    ('Periodicidade', 'Duas parcelas anuais (abril e outubro)'),
    ('Cálculo', 'Fórmula por nº de alunos, etapa e tipologia da escola'),
    ('Modalidade recomendada', 'PDDE Educação Conectada'),
])

h2(doc, 'PDDE Básico — o que cobre')
body(doc, 'O repasse principal vai direto para a conta da escola (unidade executora). Pode ser usado para:')
bullet(doc, 'Aquisição de material didático e pedagógico (livros, apostilas, jogos educativos).')
bullet(doc, 'Manutenção e pequenos reparos.')
bullet(doc, 'Capacitação de profissionais em menor escala.')
bullet(doc, 'Aquisição de equipamentos de pequeno porte.')

h2(doc, 'PDDE Educação Conectada — mais importante para IA na Escola')
body_mixed(doc, [
    ('É uma ação suplementar do PDDE voltada especificamente à ', False),
    ('universalização do acesso à internet de alta velocidade e aquisição de equipamentos ou contratação de serviços de conectividade', True),
    (' para a Educação Básica.', False),
])

h3(doc, 'Usos permitidos (2025)')
bullet(doc, 'Contratação de serviços de conectividade (internet banda larga).')
bullet(doc, 'Aquisição ou contratação de dispositivos eletrônicos (tablets, Chromebooks, notebooks para uso pedagógico).')
bullet(doc, 'Aquisição ou contratação de recursos educacionais digitais — inclui plataformas educacionais, ambientes virtuais de aprendizagem e softwares pedagógicos.')

h3(doc, 'Usos NÃO permitidos')
bullet(doc, 'Impressoras multifuncionais, caixas de som, microfones.')
bullet(doc, 'Kits de robótica (vedado pela resolução de 2024).')
bullet(doc, 'Pagamento de salários ou encargos.')

callout_box(
    doc,
    '💡 Janela de execução — PDDE Interativo',
    'O MEC reabre anualmente o módulo "Educação Conectada" na plataforma PDDE Interativo. Os gestores escolares preenchem o Plano de Aplicação Financeira (PAF) com as ações a serem custeadas. Em 2025 a janela foi de 4 a 15 de agosto. Para 2026, planejamento recomendado: comece a estruturar o PAF em junho.',
    title_color=AZUL,
    bg_hex='EEF4FF',
    border_hex='BFDBFE'
)

h2(doc, 'Como acessar')
body(doc, '1. A escola precisa ter Unidade Executora (UEx) própria — uma associação civil sem fins lucrativos constituída pela comunidade escolar.')
body(doc, '2. A UEx deve estar cadastrada no sistema PDDEWeb/SIGAP e apresentar contas regulares dos repasses anteriores.')
body(doc, '3. Durante a janela de envio do PAF no PDDE Interativo, o gestor indica a contratação da plataforma educacional de IA como "Recurso Educacional Digital".')
body(doc, '4. Após aprovação, o recurso é liberado em conta específica; a aquisição é feita pela UEx via pregão, cotação ou dispensa (conforme valor).')

add_page_break(doc)

# ================================================================
# CAPÍTULO 5: SALÁRIO-EDUCAÇÃO
# ================================================================
eyebrow(doc, 'Capítulo 5 — Contribuição social com foco na educação básica')
h1(doc, 'Salário-Educação')

key_value_table(doc, [
    ('Marco legal', 'CF art. 212 §5º · Lei 9.424/96 · Lei 9.766/98'),
    ('Natureza', 'Contribuição social paga pelas empresas (alíquota 2,5% sobre folha)'),
    ('Volume 2025 (total)', 'R$ 35,5 bilhões'),
    ('Quota Estadual e Municipal', 'R$ 21,3 bilhões (2/3 da arrecadação líquida)'),
    ('Quota Federal', '1/3 — executada pelo FNDE em programas nacionais'),
    ('Periodicidade', 'Repasses mensais — dia 20 de cada mês'),
])

h2(doc, 'Distribuição entre estados e municípios')
body_mixed(doc, [
    ('Dos R$ 21,3 bilhões da Quota Estadual e Municipal, cada ente recebe proporcionalmente ao número de alunos matriculados em sua rede, conforme o ', False),
    ('Censo Escolar do INEP', True),
    ('. O repasse é automático, por transferência constitucional, e não exige adesão a programa específico.', False),
])

h2(doc, 'O que pode ser pago com Salário-Educação')
bullet(doc, 'Manutenção e operação das escolas.')
bullet(doc, 'Transporte escolar, material didático, alimentação (desde junho/2025).')
bullet(doc, 'Equipamentos, mobiliário escolar e tecnologia educacional.')
bullet(doc, 'Formação inicial e continuada de professores (em parceria com instituições).')
bullet(doc, 'Contratação de programas pedagógicos (incluindo plataformas, currículos e soluções digitais).')

h3(doc, 'Vedações constitucionais')
bullet(doc, 'Pagamento de pessoal ativo (salários, encargos, horas extras).')
bullet(doc, 'Pagamento de aposentadorias e pensões.')

callout_box(
    doc,
    '📌 Ponto de atenção',
    'O Salário-Educação é especialmente útil para custear a parcela de PLATAFORMA + CURRÍCULO + MATERIAIS do programa de IA na Escola — exatamente a rubrica que o FUNDEB geralmente prioriza para remuneração docente. Combinar as duas fontes dá cobertura total ao programa.',
    title_color=VERDE,
    bg_hex='ECFDF5',
    border_hex='A7F3D0'
)

h2(doc, 'Como acessar')
body(doc, '1. O recurso já é depositado mensalmente na conta do FUNDEB/Educação do município. Não requer solicitação.')
body(doc, '2. A aplicação é decidida pela Secretaria de Educação, respeitando o plano de educação municipal.')
body(doc, '3. A contratação segue a Lei 14.133/2021 — pregão, dispensa ou inexigibilidade conforme o caso.')
body(doc, '4. Registrar a execução no SIOPE com os códigos de despesa adequados.')

add_page_break(doc)

# ================================================================
# CAPÍTULO 6: POLÍTICA NACIONAL DE EDUCAÇÃO DIGITAL (Lei 14.533/2023)
# ================================================================
eyebrow(doc, 'Capítulo 6 — Marco legal específico')
h1(doc, 'Política Nacional de Educação Digital (PNED)')
h3(doc, 'Lei 14.533/2023', color=CINZA_MEDIO)

key_value_table(doc, [
    ('Data de vigência', '11 de janeiro de 2023'),
    ('Objetivo', 'Garantir inserção da educação digital; estimular letramento digital, computação, programação e robótica'),
    ('Eixos', '(I) Inclusão Digital · (II) Educação Digital Escolar · (III) Capacitação · (IV) P&D em TICs'),
    ('Fontes previstas', 'Dotações orçamentárias · FUST · Funttel · Doações'),
    ('Implementação', 'Plano Plurianual federal e leis orçamentárias anuais'),
])

h2(doc, 'Por que essa lei importa para o seu projeto')
body_mixed(doc, [
    ('A PNED ', False),
    ('legitima juridicamente', True),
    (' a destinação de recursos públicos para programas de ensino de computação e IA na escola pública. Ela serve como ', False),
    ('fundamento legal', True),
    (' em pareceres jurídicos municipais sobre a aplicação de FUNDEB ou Salário-Educação em tecnologia educacional — respondendo a eventuais questionamentos do TCE ou do Ministério Público.', False),
])

h2(doc, 'Fundos setoriais vinculados')

h3(doc, 'FUST — Fundo de Universalização dos Serviços de Telecomunicações')
body(doc, 'A partir de 1º de janeiro de 2025, o FUST passa a ser fonte explícita de financiamento da educação digital (Lei 14.533/2023, art. 11, III). Os recursos do FUST, historicamente represados, foram desbloqueados em 2020 (Lei 14.109/2020) e agora têm destinação clara para conectividade escolar e recursos digitais.')

h3(doc, 'Funttel — Fundo para o Desenvolvimento Tecnológico das Telecomunicações')
body(doc, 'Destinação prioritária para P&D em TIC aplicada à educação. Gestão compartilhada entre Ministério das Comunicações e MEC.')

callout_box(
    doc,
    '💡 Uso prático',
    'A PNED raramente é uma fonte direta de caixa para o município — ela é o "escudo jurídico". Cite a Lei 14.533/2023 na exposição de motivos do processo licitatório do programa de IA: isso blinda o processo contra questionamentos de legalidade.',
    title_color=AZUL,
    bg_hex='EEF4FF',
    border_hex='BFDBFE'
)

add_page_break(doc)

# ================================================================
# CAPÍTULO 7: PBIA
# ================================================================
eyebrow(doc, 'Capítulo 7 — Plano Nacional de IA')
h1(doc, 'PBIA — Plano Brasileiro de Inteligência Artificial 2024–2028')

key_value_table(doc, [
    ('Marco', 'Lançado na 5ª Conferência Nacional de C,T&I'),
    ('Horizonte', '2024 a 2028 (5 anos)'),
    ('Volume total', 'R$ 23 bilhões'),
    ('Infraestrutura', 'R$ 5,79 bi'),
    ('Capacitação / treinamento', 'R$ 1,15 bi (inclui R$ 250 mi para 20 mil profissionais)'),
    ('Serviços públicos', 'R$ 1,76 bi'),
    ('Inovação empresarial', 'R$ 13,79 bi'),
    ('Fontes', 'FNDCT, BNDES, Orçamento União, setor privado, estatais'),
])

h2(doc, 'Onde seu projeto se encaixa')
body_mixed(doc, [
    ('O PBIA não possui rubrica direta para "IA na educação básica municipal", mas oferece ', False),
    ('duas portas de entrada relevantes', True),
    (':', False),
])

h3(doc, '1. Eixo Capacitação e Treinamento (R$ 1,15 bi)')
body(doc, 'Inclui R$ 194,2 mi para bolsas em formação de talentos em IA no sistema público e R$ 250 mi para capacitar 20 mil profissionais. Municípios podem submeter projetos em parceria com universidades ou institutos federais para acessar esse recurso via chamadas públicas do MCTI / CNPq / FINEP.')

h3(doc, '2. Eixo Aprimoramento de Serviços Públicos (R$ 1,76 bi)')
body(doc, 'Prevê investimentos em soluções de IA aplicadas à melhoria de serviços públicos — e educação é expressamente citada entre as áreas prioritárias. Programas de IA em escolas públicas com resultados mensuráveis podem concorrer a chamadas públicas futuras.')

callout_box(
    doc,
    '📅 Acompanhamento',
    'Chamadas do PBIA são publicadas regularmente no portal do MCTI (gov.br/mcti) e pelo FNDCT. Municípios interessados em ser pilotos podem se cadastrar na Rede Nacional de Pesquisa (RNP) e no SisGen para estar elegíveis a editais de pesquisa aplicada.',
    title_color=AZUL,
    bg_hex='EEF4FF',
    border_hex='BFDBFE'
)

add_page_break(doc)

# ================================================================
# CAPÍTULO 8: EMENDAS PARLAMENTARES
# ================================================================
eyebrow(doc, 'Capítulo 8 — O caminho político')
h1(doc, 'Emendas Parlamentares')

key_value_table(doc, [
    ('Marco legal', 'CF art. 166-A · LC 210/2024 (transparência)'),
    ('Modalidades', 'Individual (deputado/senador) · Bancada · Comissão · Relator'),
    ('LOA 2026 — educação/cultura', 'R$ 2,3 bilhões alocados em emendas'),
    ('Educação básica 2026', '+24,1% vs. 2025'),
    ('Emendas individuais 2026', '932 apresentadas'),
    ('Percentual impositivo', '50% executadas em ações de saúde (emendas individuais); restante flexível'),
])

h2(doc, 'Por que emendas são estratégicas para IA na Escola')
body_mixed(doc, [
    ('Emendas parlamentares são ', False),
    ('a fonte mais flexível e politicamente estratégica', True),
    (' para programas inovadores como IA na educação básica. O parlamentar pode direcionar valores substanciais a projetos específicos do município, geralmente com liberação mais rápida que outras fontes — e o prefeito/secretário se beneficia do apoio político visível.', False),
])

h2(doc, 'Como solicitar — passo a passo')
bullet(doc, 'Identifique deputados federais e senadores com base eleitoral no seu município ou região.')
bullet(doc, 'Prepare um "projeto-síntese" de 2 páginas com: objetivo, volume de alunos beneficiados, cronograma, valor solicitado e indicadores de impacto.')
bullet(doc, 'Agende reuniões nos gabinetes em Brasília (preferencialmente entre agosto e outubro, antes do encerramento da LOA).')
bullet(doc, 'A emenda deve ser direcionada a uma ação orçamentária específica do MEC/FNDE (ex: "apoio à manutenção da educação básica" — ação 0509, ou "transferências voluntárias para educação" via FNDE).')
bullet(doc, 'Após aprovação da LOA, o município formaliza a adesão e cumpre as exigências do FNDE para liberação.')

callout_box(
    doc,
    '📌 Dica política',
    'Emendas parlamentares destinadas a "programa-piloto de Inteligência Artificial na rede municipal" costumam ter alta aprovação — é um tema moderno, bem visto na mídia e gera "marca" para o parlamentar que apadrinha. Valor típico de uma emenda individual em 2026: de R$ 200 mil a R$ 3 milhões por projeto.',
    title_color=VERDE,
    bg_hex='ECFDF5',
    border_hex='A7F3D0'
)

add_page_break(doc)

# ================================================================
# CAPÍTULO 9: BNDES / FIIS
# ================================================================
eyebrow(doc, 'Capítulo 9 — Crédito de longo prazo')
h1(doc, 'BNDES — Fundo de Investimento em Infraestrutura Social (FIIS)')

key_value_table(doc, [
    ('Lançamento', 'Outubro de 2025'),
    ('Volume total', 'R$ 20 bilhões (educação + saúde)'),
    ('Taxa de juros (entes públicos)', '8,1% a 10,1% a.a.'),
    ('Prazo', 'Até 20 anos'),
    ('Contratantes', 'Estados, municípios e Distrito Federal'),
])

h2(doc, 'O que o FIIS financia')
bullet(doc, 'Construção, ampliação e modernização de unidades escolares (creches, escolas de tempo integral).')
bullet(doc, 'Aquisição de mobiliário, equipamentos e infraestrutura de TI.')
bullet(doc, 'Infraestrutura de conectividade interna e externa.')
bullet(doc, 'Dispositivos tecnológicos e conectividade pedagógica.')

h2(doc, 'BNDES FUST Escolas Conectadas (chamada específica)')
body(doc, 'Edital lançado em dezembro/2025 com R$ 53,3 milhões em recursos não-reembolsáveis para conectar 1.258 escolas públicas do Norte e Nordeste. Inscrições de 1º dez/25 a 23 jan/26. Indica a tendência de abertura de novas janelas de seleção pública em 2026–2028.')

callout_box(
    doc,
    '⚠ Avaliação',
    'Crédito BNDES é uma opção sólida, mas implica endividamento do município e exige capacidade fiscal (RGF e Lei de Responsabilidade Fiscal). Para programas com custo anual baixo (R$ 0,95/aluno/dia letivo), geralmente é mais eficiente combinar FUNDEB + PDDE + emendas do que tomar crédito.',
    title_color=RGBColor(0x7F, 0x1D, 0x1D),
    bg_hex='FEF2F2',
    border_hex='FCA5A5'
)

add_page_break(doc)

# ================================================================
# CAPÍTULO 10: COMPROMISSO CRIANÇA ALFABETIZADA
# ================================================================
eyebrow(doc, 'Capítulo 10 — Política complementar')
h1(doc, 'Compromisso Nacional Criança Alfabetizada')

key_value_table(doc, [
    ('Instituído', 'Junho de 2023'),
    ('Volume', 'R$ 1 bi (2023) + R$ 2 bi em 3 anos subsequentes'),
    ('Adesão', '100% dos estados · 99,8% dos municípios'),
    ('Foco', 'Alfabetização até o 2º ano do Ensino Fundamental'),
    ('Tipo de apoio', 'Técnico e financeiro — transferência condicionada a metas'),
])

h2(doc, 'Como se conecta com IA na Escola')
body(doc, 'Embora o Compromisso Alfabetização tenha foco nos anos iniciais, ele financia formação de professores, materiais complementares e plataformas pedagógicas. Programas que integrem IA ao ensino da alfabetização (ex: tutores virtuais de leitura, corretores automatizados de redação, plataformas adaptativas) podem ser enquadrados nessa linha — desde que alinhados às diretrizes estruturantes do Compromisso.')

h3(doc, 'Eixos financiados')
bullet(doc, 'Gestão e Governança (coordenação municipal).')
bullet(doc, 'Formação de Profissionais da Educação.')
bullet(doc, 'Infraestrutura Física e Pedagógica.')
bullet(doc, 'Reconhecimento de Boas Práticas.')
bullet(doc, 'Sistemas de Avaliação.')

add_page_break(doc)

# ================================================================
# CAPÍTULO 11: OUTRAS FONTES
# ================================================================
eyebrow(doc, 'Capítulo 11 — Fontes complementares')
h1(doc, 'Outras fontes que podem compor o orçamento')

h2(doc, 'Orçamento Próprio do Município (LOA)')
body_mixed(doc, [
    ('A Constituição Federal (art. 212) exige que os municípios apliquem ', False),
    ('no mínimo 25% da receita de impostos', True),
    (' em Manutenção e Desenvolvimento do Ensino (MDE). Parte desses recursos pode ser destinada diretamente ao programa — por decisão administrativa da secretaria, respeitando a Lei Orçamentária Anual (LOA) aprovada na Câmara Municipal.', False),
])

h2(doc, 'Royalties do Petróleo e Fundo Especial')
body(doc, 'Municípios produtores (ou confrontantes com campos de petróleo e gás) recebem royalties que, pela Lei 12.858/2013, devem ter pelo menos 75% aplicados em educação. Exemplos: Campos dos Goytacazes (RJ), Macaé (RJ), Mangaratiba (RJ), entre outros litorâneos e sub-andinos.')

h2(doc, 'Fundo Social do Pré-Sal')
body(doc, 'Parcela destinada por lei à educação (Lei 12.858/2013). Rendimentos repassados a entes federativos com critério de desempenho — pode complementar programas estruturantes.')

h2(doc, 'Convênios MEC — Plano de Ações Articuladas (PAR)')
body(doc, 'O PAR é o instrumento de planejamento plurianual do MEC para apoio técnico e financeiro. Municípios cadastrados no Simec podem submeter projetos de tecnologia educacional para obtenção de recursos voluntários do MEC/FNDE.')

h2(doc, 'Parcerias com Terceiro Setor e Fundações')
body(doc, 'Fundação Lemann, Itaú Social, Fundação Telefônica Vivo, Fundação Roberto Marinho — possuem editais recorrentes para cofinanciar programas de educação digital em redes municipais. A contrapartida costuma ser de 20% a 50%.')

h2(doc, 'Compromisso Nacional pela Educação Básica (em construção)')
body(doc, 'Nova política em articulação no MEC (2025-2026) que deve destinar recursos para apoiar redes municipais na implementação do Novo Ensino Médio, da BNCC Computação e da alfabetização. Fontes atentas ao Diário Oficial da União e ao Portal MEC podem se antecipar.')

add_page_break(doc)

# ================================================================
# CAPÍTULO 12: CHECKLIST
# ================================================================
eyebrow(doc, 'Capítulo 12 — Mão à obra')
h1(doc, 'Checklist de preparação — o que sua secretaria precisa ter em mãos')

h2(doc, 'Documentação institucional')
bullet(doc, 'Plano Municipal de Educação (PME) vigente com menção à BNCC Computação ou educação digital.')
bullet(doc, 'Parecer do Conselho Municipal de Educação aprovando a implementação.')
bullet(doc, 'Decreto ou Portaria municipal instituindo o programa como política pública local.')
bullet(doc, 'CNPJ municipal regular, certidões negativas (federal, estadual, municipal, FGTS, trabalhista).')
bullet(doc, 'Demonstrativo de aplicação mínima de 25% em educação (último exercício).')

h2(doc, 'Documentação técnica do programa')
bullet(doc, 'Projeto pedagógico do programa com alinhamento explícito à BNCC Computação (3 eixos).')
bullet(doc, 'Planos de aula ano a ano (1º ao 9º ano) alinhados à BNCC.')
bullet(doc, 'Cronograma de formação dos professores (mínimo 40h certificadas).')
bullet(doc, 'Especificação técnica da plataforma (segurança, LGPD, funcionamento offline, acessibilidade).')
bullet(doc, 'Indicadores de acompanhamento (matrícula ativa, engajamento, conclusão).')

h2(doc, 'Processo administrativo / licitatório')
bullet(doc, 'Dotação orçamentária com classificação funcional-programática correta.')
bullet(doc, 'Justificativa de contratação (inexigibilidade ou licitação).')
bullet(doc, 'Publicação no Diário Oficial e sistemas de transparência.')
bullet(doc, 'Contrato com cláusulas de SLA, propriedade intelectual dos dados e rescisão.')
bullet(doc, 'Registro da execução no SIOPE com o código correto de natureza de despesa.')

callout_box(
    doc,
    '🤝 Suporte do programa IA na Escola',
    'Nossa equipe jurídica apoia a secretaria em todas as etapas: enquadramento orçamentário, parecer técnico para o processo licitatório, texto-base de decreto municipal, mapeamento de emendas parlamentares disponíveis e registro SIOPE correto. Esse suporte é gratuito e faz parte da proposta comercial.',
    title_color=VERDE,
    bg_hex='ECFDF5',
    border_hex='A7F3D0'
)

add_page_break(doc)

# ================================================================
# CAPÍTULO 13: COMBINAÇÕES RECOMENDADAS
# ================================================================
eyebrow(doc, 'Capítulo 13 — Receitas testadas')
h1(doc, 'Combinações de fontes recomendadas por perfil de município')

h2(doc, 'Município pequeno (até 5.000 alunos)')
body(doc, 'Investimento anual estimado: R$ 50 mil a R$ 150 mil.')
bullet(doc, 'FUNDEB (70%): cobre currículo + formação inicial.')
bullet(doc, 'PDDE Educação Conectada (20%): cobre plataforma e conectividade nas escolas-piloto.')
bullet(doc, 'Salário-Educação (10%): complementa materiais físicos e expansão.')

h2(doc, 'Município médio (5.000 a 30.000 alunos)')
body(doc, 'Investimento anual estimado: R$ 150 mil a R$ 800 mil.')
bullet(doc, 'FUNDEB (50%): currículo + plataforma + formação.')
bullet(doc, 'Salário-Educação (25%): expansão, materiais, mentorias.')
bullet(doc, 'Emenda parlamentar (15%): instalação inicial e equipamentos.')
bullet(doc, 'PDDE Educação Conectada (10%): ações pontuais por escola.')

h2(doc, 'Município grande (30.000+ alunos)')
body(doc, 'Investimento anual estimado: R$ 800 mil a R$ 5 milhões.')
bullet(doc, 'FUNDEB (40%): base estrutural do programa.')
bullet(doc, 'Emendas parlamentares (25%): expansão e marco político.')
bullet(doc, 'Salário-Educação (20%): operação continuada.')
bullet(doc, 'BNDES FIIS (10%): se houver obra de infraestrutura associada.')
bullet(doc, 'PBIA / chamadas MCTI (5%): projeto-piloto com dimensão de pesquisa.')

add_page_break(doc)

# ================================================================
# FONTES
# ================================================================
eyebrow(doc, 'Referências')
h1(doc, 'Fontes consultadas')

body(doc, 'Todas as informações deste guia são baseadas em fontes oficiais ou em reportagens de veículos reconhecidos. Para consulta atualizada, recomenda-se acessar diretamente os portais indicados.', size=10, color=CINZA_MEDIO)

h3(doc, 'Marcos legais')
bullet(doc, 'Resolução CNE/CEB nº 2/2025 — BNCC Computação obrigatória em 2026.')
bullet(doc, 'Lei 14.533/2023 — Política Nacional de Educação Digital (planalto.gov.br).')
bullet(doc, 'Lei 14.113/2020 — Novo FUNDEB.')
bullet(doc, 'Lei 11.947/2009 — PDDE.')
bullet(doc, 'Lei 9.766/98 — Salário-Educação.')
bullet(doc, 'Constituição Federal, arts. 208, 211, 212 e 213.')
bullet(doc, 'LDB — Lei 9.394/96, arts. 70 e 71.')

h3(doc, 'Dados orçamentários')
bullet(doc, 'FNDE — repasses 2025 (gov.br/fnde).')
bullet(doc, 'Agência Gov — Salário-Educação R$ 35,5 bi em 2025.')
bullet(doc, 'Câmara dos Deputados — Orçamento 2026, R$ 2,3 bi em emendas para educação e cultura.')
bullet(doc, 'MCTI — Plano Brasileiro de IA (PBIA) 2024-2028.')
bullet(doc, 'BNDES — Fundo de Investimento em Infraestrutura Social (FIIS).')
bullet(doc, 'Brasil 61 — FUNDEB tem estimativa de R$ 325,5 bi em 2025.')

h3(doc, 'Contexto educacional')
bullet(doc, 'INEP — IDEB 2023; PISA 2022 (Brasil).')
bullet(doc, 'INAF 2024 — Indicador de Alfabetismo Funcional.')
bullet(doc, 'Fundação Lemann — implementação da BNCC Computação.')
bullet(doc, 'UNDIME — orientações sobre PDDE e FUNDEB.')
bullet(doc, 'Fundação Telefônica Vivo — levantamento de implementação de computação nos estados.')

# ================================================================
# RODAPÉ FINAL / CONTATO
# ================================================================
add_page_break(doc)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(80)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('IA NA ESCOLA')
r.font.name = 'Calibri'
r.font.size = Pt(24)
r.font.bold = True
r.font.color.rgb = AZUL

body(doc, 'Inteligência Artificial para a educação pública brasileira.', align=WD_ALIGN_PARAGRAPH.CENTER, size=13, color=CINZA_MEDIO)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(40)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('Converse com nosso time de relações com o setor público')
r.font.name = 'Calibri'
r.font.size = Pt(14)
r.font.bold = True
r.font.color.rgb = AZUL

body(doc, 'Diagnóstico gratuito do seu município em menos de 2 minutos.', align=WD_ALIGN_PARAGRAPH.CENTER, size=11)
body(doc, 'Proposta personalizada em até 24 horas úteis.', align=WD_ALIGN_PARAGRAPH.CENTER, size=11)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(30)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('ianaescola.com.br')
r.font.name = 'Calibri'
r.font.size = Pt(14)
r.font.color.rgb = LARANJA
r.font.bold = True

# disclaimer final
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(50)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('Este documento foi elaborado com base em legislação e fontes oficiais de referência em abril de 2026. Valores, prazos e regras podem sofrer atualizações. Para a versão mais recente, consulte diretamente os órgãos federais responsáveis (MEC, FNDE, INEP, MCTI, BNDES) ou nossa equipe jurídica.')
r.font.name = 'Calibri'
r.font.size = Pt(9)
r.font.italic = True
r.font.color.rgb = CINZA_CLARO

# ============== SALVAR ==============
out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                   'Guia-Financiamento-BNCC-Computacao-IA-na-Escola.docx')
doc.save(out)
print(f'OK: {out}')
print(f'Tamanho: {os.path.getsize(out):,} bytes')
