#!/usr/bin/env python3
"""Gera a apresentação mensal de resultado (.pptx) a partir de um JSON de dados.

Uso:
    python gerar_apresentacao.py --dados dados.json --saida resultado.pptx [--template template.pptx] [--logo logo.png]

- dados.json: números do mês e textos (veja plugin/skills/apresentacao-resultado-mensal/references/schema-dados.md).
- template.pptx (opcional): layout/identidade visual da empresa. Sem template, usa um layout 16:9 limpo.
- logo (opcional): imagem colocada no canto superior esquerdo de todos os slides de conteúdo.
"""
import argparse
import copy
import json
import math
import sys

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

MESES = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez']
MESES_LONGOS = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto',
                'Setembro', 'Outubro', 'Novembro', 'Dezembro']
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
NO_STYLE_TABLE = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'

CORES_PADRAO = {
    'primaria': '2E83C3', 'escura': '2C3C43', 'positivo': '2E946B', 'alerta': 'E09F3E',
    'negativo': 'C0392B', 'texto_secundario': '6B7B82', 'card': 'EEF6FB', 'grade': 'DDE3E6',
    'neutro': '9AA8AE',
}


# ----------------------------------------------------------------------------- formatação
def brl(v, casas=2):
    if v is None:
        return 'R$ -'
    if abs(v) < 0.005:
        return 'R$ -'
    s = f'{v:,.{casas}f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
    return 'R$ ' + s


def pct(x):
    return f'{x * 100:.2f}%'.replace('.', ',')


def mil(v):
    return f'{int(v / 1000 + 0.5):,} mil'.replace(',', '.')


def rgb(h):
    return RGBColor.from_string(h.replace('#', '').upper())


# ----------------------------------------------------------------------------- contexto
class Ctx:
    def __init__(self, dados, template, logo):
        self.d = dados
        lay = dados.get('layout', {})
        cores = dict(CORES_PADRAO)
        cores.update(lay.get('cores', {}))
        self.cor = {k: rgb(v) for k, v in cores.items()}
        self.cor['branco'] = rgb('FFFFFF')
        self.cor_hex = cores
        if template:
            self.prs = Presentation(template)
        else:
            self.prs = Presentation()
            self.prs.slide_width = Inches(13.333)
            self.prs.slide_height = Inches(7.5)
        self.W = self.prs.slide_width / 914400
        self.H = self.prs.slide_height / 914400
        self.x0 = lay.get('x_min', 0.74)
        self.x1 = lay.get('x_max', self.W - 0.74)
        self.cw = self.x1 - self.x0
        self.logo = logo or lay.get('logo')
        self.fonte = lay.get('fonte')
        self.y_sub = 1.55
        self.y_cont = 2.05
        self.y_rod = self.H - 0.75
        self._layouts()

    # escolha de layouts
    def _layouts(self):
        nomes_titulo = ['somente título', 'somente titulo', 'title only', 'apenas título', 'apenas titulo']
        nomes_capa = ['slide de título', 'slide de titulo', 'title slide', 'título', 'titulo']
        self.L_conteudo = None
        self.L_capa = None
        for l in self.prs.slide_layouts:
            n = l.name.strip().lower()
            if self.L_conteudo is None and n in nomes_titulo:
                self.L_conteudo = l
            if self.L_capa is None and n in nomes_capa:
                self.L_capa = l
        if self.L_conteudo is None:
            # layout com só o placeholder de título
            for l in self.prs.slide_layouts:
                tipos = [ph.placeholder_format.type for ph in l.placeholders]
                if len(tipos) >= 1 and any(ph.placeholder_format.idx == 0 for ph in l.placeholders) and len(tipos) <= 4:
                    self.L_conteudo = l
                    break
        if self.L_conteudo is None:
            self.L_conteudo = self.prs.slide_layouts[-1]
        if self.L_capa is None:
            self.L_capa = self.prs.slide_layouts[0]
        if self.logo:
            self._logo_no_layout(self.L_conteudo, mover_titulo=True)

    def _logo_no_layout(self, layout, mover_titulo):
        from PIL import Image
        with Image.open(self.logo) as im:
            w, h = im.size
        lw = 2.0
        lh = lw * h / w
        if lh > 0.9:
            lh = 0.9
            lw = lh * w / h
        self.logo_w = lw
        pic = layout.shapes._spTree
        # adiciona via slide temporário para reaproveitar o add_picture do python-pptx
        tmp = self.prs.slides.add_slide(layout)
        p = tmp.shapes.add_picture(self.logo, Inches(0.55), Inches(0.32), Inches(lw), Inches(lh))
        rid = p._element.blipFill.blip.rEmbed
        img_part = tmp.part.related_part(rid)
        new_rid = layout.part.relate_to(img_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
        el = copy.deepcopy(p._element)
        el.blipFill.blip.rEmbed = new_rid
        el.nvPicPr.cNvPr.set('id', '901')
        el.nvPicPr.cNvPr.set('name', 'Logo')
        el.nvPicPr.cNvPr.set('descr', 'Logo da empresa')
        pic.append(el)
        # remove o slide temporário
        lst = self.prs.slides._sldIdLst
        sid = list(lst)[-1]
        self.prs.part.drop_rel(sid.rId)
        lst.remove(sid)
        if mover_titulo:
            for ph in layout.placeholders:
                if ph.placeholder_format.idx == 0:
                    ph.left = Inches(0.55 + lw + 0.3)
                    ph.top = Inches(0.32)
                    ph.width = Inches(max(4.0, self.x1 - (0.55 + lw + 0.3)))
                    ph.height = Inches(max(lh, 0.8))
                    ph.text_frame._bodyPr.set('anchor', 'ctr')

    # ------------------------------------------------------------------ primitivas
    def slide(self, titulo, notas=None):
        s = self.prs.slides.add_slide(self.L_conteudo)
        if s.shapes.title is not None:
            s.shapes.title.text_frame.text = titulo
            sp = s.shapes.title._element.spPr
            for c in list(sp):
                sp.remove(c)
        else:
            x = 0.55 + (self.logo_w + 0.3 if self.logo else 0)
            self.texto(s, x, 0.35, self.x1 - x, 0.9, [[(titulo, 32, False, self.cor['primaria'])]], anchor=MSO_ANCHOR.MIDDLE)
        if notas:
            s.notes_slide.notes_text_frame.text = notas
        return s

    def texto(self, s, x, y, w, h, linhas, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, espaco=0):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, linha in enumerate(linhas):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            if espaco:
                p.space_after = Pt(espaco)
            for t, tam, neg, cor in linha:
                r = p.add_run()
                r.text = t
                r.font.size = Pt(tam)
                r.font.bold = neg
                r.font.color.rgb = cor
                if self.fonte:
                    r.font.name = self.fonte
        return tb

    def subtitulo(self, s, t):
        self.texto(s, self.x0, self.y_sub, self.cw, 0.4, [[(t, 13, False, self.cor['texto_secundario'])]])

    def rodape(self, s, t):
        self.texto(s, self.x0, self.y_rod, self.cw, 0.3, [[(t, 10, False, self.cor['texto_secundario'])]])

    def card(self, s, x, y, w, h, rotulo, valor, nota, cor, tam=18, fundo=None):
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        b.adjustments[0] = 0.08
        b.fill.solid()
        b.fill.fore_color.rgb = fundo or self.cor['card']
        b.line.fill.background()
        b.shadow.inherit = False
        tf = b.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.14)
        for i, (t, tm, ng, c) in enumerate([(rotulo, 11, False, self.cor['texto_secundario']),
                                             (valor, tam, True, cor), (nota, 10, False, self.cor['texto_secundario'])]):
            if not t:
                continue
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = t
            r.font.size = Pt(tm)
            r.font.bold = ng
            r.font.color.rgb = c

    def cards(self, s, itens, y=None, h=1.1):
        y = self.y_cont if y is None else y
        n = len(itens)
        gap = 0.2
        w = (self.cw - gap * (n - 1)) / n
        tam = 20 if n <= 3 else (16 if n <= 5 else 14)
        for k, (rot, val, nota, cor) in enumerate(itens):
            self.card(s, self.x0 + k * (w + gap), y, w, h, rot, val, nota, cor, tam)

    def badge(self, s, x, y, n, cor, d=0.42):
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        c.fill.solid()
        c.fill.fore_color.rgb = cor
        c.line.fill.background()
        c.shadow.inherit = False
        tf = c.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(n)
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = self.cor['branco']

    def tabela(self, s, x, y, larguras, linhas, fundos, alinh=None, alt=0.3, tam=10, negrito=(), cores_texto=None, margem=0.06):
        n = len(linhas)
        gt = s.shapes.add_table(n, len(larguras), Inches(x), Inches(y), Inches(sum(larguras)), Inches(alt * n))
        t = gt.table
        tp = t._tbl.tblPr
        tp.set('firstRow', '0')
        tp.set('bandRow', '0')
        sid = tp.find(f'{{{NS_A}}}tableStyleId')
        if sid is not None:
            sid.text = NO_STYLE_TABLE
        for j, w in enumerate(larguras):
            t.columns[j].width = Inches(w)
        for i, linha in enumerate(linhas):
            t.rows[i].height = Inches(alt)
            for j, v in enumerate(linha):
                c = t.cell(i, j)
                c.margin_left = c.margin_right = Inches(margem)
                c.margin_top = c.margin_bottom = Inches(0.01)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                f = fundos[i][j] if isinstance(fundos[i], list) else fundos[i]
                c.fill.solid()
                c.fill.fore_color.rgb = f
                p = c.text_frame.paragraphs[0]
                p.alignment = alinh[j] if alinh else (PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
                r = p.add_run()
                r.text = v
                r.font.size = Pt(tam)
                r.font.bold = (i == 0 or i in negrito)
                if cores_texto and cores_texto[i] and cores_texto[i][j] is not None:
                    r.font.color.rgb = cores_texto[i][j]
                else:
                    r.font.color.rgb = self.cor['branco'] if i == 0 else self.cor['escura']
        return t

    def mover(self, el, pos):
        lst = self.prs.slides._sldIdLst
        lst.remove(el)
        lst.insert(pos, el)


# ----------------------------------------------------------------------------- cálculos
def calcular(d):
    M = d['mes_referencia']
    fr = d['frentes']
    for f in fr:
        fm = f.get('faturamento_mensal', [])
        f['_fat'] = [(fm[i] if i < len(fm) and fm[i] is not None else 0.0) for i in range(M)]
    total_mes = [sum(f['_fat'][i] for f in fr) for i in range(M)]
    receita = sum(f['receita_mes'] for f in fr)
    contas = [(g['nome'], c['nome'], float(c['valor'])) for g in d['despesas']['grupos'] for c in g['contas']]
    despesa = sum(v for _, _, v in contas)
    for g in d['despesas']['grupos']:
        g['_total'] = sum(float(c['valor']) for c in g['contas'])
        if 'total' in g and abs(g['total'] - g['_total']) > 0.02:
            print(f"AVISO: soma das contas de '{g['nome']}' ({g['_total']:.2f}) difere do total informado ({g['total']:.2f})", file=sys.stderr)
    if 'receita_total' in d and abs(d['receita_total'] - receita) > 0.02:
        print(f"AVISO: soma das frentes ({receita:.2f}) difere de receita_total ({d['receita_total']:.2f})", file=sys.stderr)
    return dict(M=M, total_mes=total_mes, receita=receita, despesa=despesa, lucro=receita - despesa, contas=contas)


def variacao(atual, anterior):
    if anterior in (None, 0):
        return None
    return (atual - anterior) / anterior


# ----------------------------------------------------------------------------- slides
def capa(cx, K):
    d = cx.d
    s = cx.prs.slides.add_slide(cx.L_capa)
    M = K['M']
    tit = d.get('titulo', f"Resultado {d['ano']}")
    sub = d.get('subtitulo', f"Faturamento {d['empresa']} | Janeiro a {MESES_LONGOS[M - 1]}")
    frentes = '  |  '.join(f['nome'] for f in d['frentes'])
    phs = {ph.placeholder_format.idx: ph for ph in s.placeholders}
    if 0 in phs:
        phs[0].text_frame.text = tit
    else:
        cx.texto(s, cx.x0, 2.6, cx.cw, 1.2, [[(tit, 44, True, cx.cor['escura'])]])
    if 1 in phs:
        tf = phs[1].text_frame
        tf.text = sub
        p = tf.add_paragraph()
        p.text = frentes
    else:
        cx.texto(s, cx.x0, 3.9, cx.cw, 1.0, [[(sub, 20, False, cx.cor['texto_secundario'])], [(frentes, 16, False, cx.cor['texto_secundario'])]])
    for idx, ph in phs.items():
        if idx not in (0, 1) and not ph.has_text_frame:
            continue
        if idx not in (0, 1) and ph.has_text_frame and not ph.text_frame.text:
            ph._element.getparent().remove(ph._element)
    if cx.logo:
        s.shapes.add_picture(cx.logo, Inches(0.55), Inches(0.4), Inches(2.6))


def intro_resultado(cx, K):
    d, M = cx.d, K['M']
    tot = K['total_mes']
    acum = sum(tot)
    ativos = [v for v in tot if v]
    media = acum / max(len(ativos), 1)
    principal = max(d['frentes'], key=lambda f: sum(f['_fat']))
    peso = sum(principal['_fat']) / acum if acum else 0
    v = variacao(tot[-1], tot[0])
    s = cx.slide('Resultado: introdução', d.get('textos', {}).get('notas_intro_resultado'))
    cx.subtitulo(s, f"Faturamento {d['empresa']} de janeiro a {MESES_LONGOS[M - 1].lower()} de {d['ano']}")
    cx.cards(s, [('Acumulado', brl(acum, 0), f'Jan a {MESES[M - 1]}', cx.cor['escura']),
                 ('Média mensal', brl(media, 0), f'{len(ativos)} meses', cx.cor['primaria']),
                 (MESES_LONGOS[M - 1], brl(tot[-1], 0), (('+' if v and v > 0 else '') + pct(v) + ' vs janeiro') if v is not None else '',
                  cx.cor['positivo'] if (v or 0) >= 0 else cx.cor['negativo']),
                 (f"Peso {principal['nome']}", pct(peso), 'do acumulado', cx.cor['alerta'])])
    frase = d.get('textos', {}).get('intro_resultado') or (
        'Evolução mensal do faturamento por frente (' + ', '.join(f['nome'] for f in d['frentes']) +
        '), com a variação sobre o mês anterior e o ticket médio da receita por paciente.')
    cx.texto(s, cx.x0, 3.55, cx.cw, 1.5, [[(frase, 16, False, cx.cor['escura'])]])


def balancete(cx, K):
    d = cx.d
    R = K['receita']
    blocos = []
    blocos.append(('Receita', R, cx.cor['primaria'], [(f['nome'], f['receita_mes']) for f in d['frentes']]))
    for g in d['despesas']['grupos']:
        blocos.append((g['nome'], g['_total'], cx.cor.get(g.get('cor', 'escura'), cx.cor['escura']),
                       [(c['nome'], float(c['valor'])) for c in g['contas']]))
    blocos.append(('Total Receita', R, cx.cor['positivo'], [('Total Despesa', K['despesa']), ('Lucro', K['lucro'])]))
    alt = 0.29
    max_linhas = int((cx.y_rod - 0.15 - cx.y_cont) / alt)
    col_w = (cx.cw - 0.2) / 2
    larg = [col_w - 2.1, 1.35, 0.75]
    # quebra blocos grandes
    pecas = []
    for nome, tot, cor, linhas in blocos:
        partes = [linhas[i:i + max_linhas - 1] for i in range(0, max(len(linhas), 1), max_linhas - 1)] or [[]]
        for k, p in enumerate(partes):
            pecas.append(((nome if k == 0 else nome + ' (cont.)'), tot, cor, p))
    # distribui em colunas
    slides_cols = [[[]]]
    usado = 0
    for pc in pecas:
        n = len(pc[3]) + 1
        if usado + n > max_linhas and usado > 0:
            if len(slides_cols[-1]) == 1:
                slides_cols[-1].append([])
            else:
                slides_cols.append([[]])
            usado = 0
        slides_cols[-1][-1].append(pc)
        usado += n + 1
    total = len(slides_cols)
    for si, cols in enumerate(slides_cols):
        tit = f"Balancete {MESES[K['M'] - 1]}/{str(d['ano'])[2:]}" + (f' ({si + 1}/{total})' if total > 1 else '')
        s = cx.slide(tit)
        cx.subtitulo(s, 'Balancete demonstrativo do mês. % sobre a receita total.')
        for ci, col in enumerate(cols):
            y = cx.y_cont
            x = cx.x0 + ci * (col_w + 0.2)
            for nome, tot, cor, linhas in col:
                rows = [[nome, brl(tot), pct(tot / R)]] + [[n, brl(v), pct(v / R)] for n, v in linhas]
                fundos = [cor] + [cx.cor['branco'] if i % 2 else rgb('F6FAFC') for i in range(len(linhas))]
                cx.tabela(s, x, y, larg, rows, fundos, alt=alt, tam=10)
                y += alt * len(rows) + alt


def faturamento(cx, K):
    M = K['M']
    for f in cx.d['frentes']:
        vals = f['_fat']
        s = cx.slide(f"Faturamento {f['nome']}")
        cx.subtitulo(s, f"{f.get('descricao', f['nome'])}  ·  valores faturados por mês, Jan a {MESES[M - 1]}/{cx.d['ano']}")
        ativos = [v for v in vals if v]
        acum = sum(vals)
        var = variacao(vals[-1], vals[-2]) if M > 1 else None
        cx.cards(s, [(f'Acumulado Jan a {MESES[M - 1]}', brl(acum, 0), '', cx.cor['escura']),
                     ('Média mensal', brl(acum / max(len(ativos), 1), 0), f'{len(ativos)} meses com faturamento', cx.cor['escura']),
                     (f'{MESES[M - 1]} vs {MESES[M - 2]}' if M > 1 else MESES[0],
                      ((('+' if var > 0 else '') + pct(var)) if var is not None else '-'),
                      f'{MESES[M - 1]}: {brl(vals[-1], 0)}',
                      cx.cor['positivo'] if (var or 0) >= 0 else cx.cor['negativo'])], y=2.05, h=0.95)
        cd = CategoryChartData(number_format='#,##0," mil"')
        cd.categories = MESES[:M]
        cd.add_series(f['nome'], vals)
        gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(cx.x0 - 0.14), Inches(3.15), Inches(cx.cw + 0.1), Inches(3.3), cd)
        ch = gf.chart
        ch.has_legend = False
        ch.has_title = False
        ch.font.size = Pt(11)
        ch.font.color.rgb = cx.cor['texto_secundario']
        ser = ch.plots[0].series[0]
        ser.smooth = False
        ser.format.line.color.rgb = cx.cor['primaria']
        ser.format.line.width = Pt(2.75)
        ser.marker.style = XL_MARKER_STYLE.CIRCLE
        ser.marker.size = 8
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = cx.cor['primaria']
        ser.marker.format.line.color.rgb = cx.cor['branco']
        for i, v in enumerate(vals):
            dl = ser.points[i].data_label
            dl.position = XL_LABEL_POSITION.ABOVE
            tf = dl.text_frame
            r = tf.paragraphs[0].add_run()
            r.text = mil(v)
            r.font.size = Pt(10)
            r.font.bold = True
            r.font.color.rgb = cx.cor['escura']
            if i == 0 or (vals[i - 1] == 0 and v == 0):
                continue
            p2 = tf.add_paragraph()
            r = p2.add_run()
            r.font.size = Pt(9)
            r.font.bold = True
            if vals[i - 1] == 0:
                r.text = 'início'
                r.font.color.rgb = cx.cor['primaria']
            else:
                dv = (v - vals[i - 1]) / vals[i - 1]
                seta = '▲ +' if dv > 0 else ('▼ ' if dv < 0 else '')
                r.text = seta + pct(dv)
                r.font.color.rgb = cx.cor['positivo'] if dv > 0 else (cx.cor['negativo'] if dv < 0 else cx.cor['texto_secundario'])
        va = ch.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = cx.cor['grade']
        va.format.line.fill.background()
        va.tick_labels.number_format = '#,##0," mil"'
        va.tick_labels.number_format_is_linked = False
        va.tick_labels.font.size = Pt(10)
        va.minimum_scale = 0
        va.maximum_scale = max(max(vals), 1) * 1.25
        ca = ch.category_axis
        ca.format.line.color.rgb = cx.cor['grade']
        cx.rodape(s, 'Percentual = variação em relação ao mês anterior.')


def ticket_receita(cx, K):
    fr = [f for f in cx.d['frentes'] if f.get('pacientes')]
    if not fr:
        return
    R = sum(f['receita_mes'] for f in fr)
    P = sum(f['pacientes'] for f in fr)
    s = cx.slide('Ticket médio da receita')
    cx.subtitulo(s, 'Receita do mês dividida pelo número de pacientes de cada frente')
    paleta = [cx.cor['primaria'], cx.cor['positivo'], cx.cor['alerta'], cx.cor['escura'], cx.cor['neutro']]
    itens = [(f['nome'], brl(f['receita_mes'] / f['pacientes'], 0), f"{f['pacientes']} paciente{'s' if f['pacientes'] > 1 else ''}", paleta[i % 5]) for i, f in enumerate(fr)]
    itens.append(('Geral', brl(R / P, 0), f'{P} pacientes', cx.cor['negativo']))
    cx.cards(s, itens[:6])
    rows = [['Frente', 'Receita do mês', 'Pacientes', 'Ticket médio', '% da receita']]
    fundos = [cx.cor['escura']]
    for f in fr:
        rows.append([f['nome'], brl(f['receita_mes']), str(f['pacientes']), brl(f['receita_mes'] / f['pacientes']), pct(f['receita_mes'] / R)])
        fundos.append(cx.cor['branco'])
    rows.append(['Total', brl(R), str(P), brl(R / P), '100,00%'])
    fundos.append(cx.cor['card'])
    w = cx.cw
    cx.tabela(s, cx.x0, 3.5, [w * 0.23, w * 0.22, w * 0.15, w * 0.22, w * 0.18], rows, fundos, alt=min(0.45, 2.9 / len(rows)), tam=12, negrito=(len(rows) - 1,))
    cx.rodape(s, 'Ticket médio = receita da frente ÷ pacientes atendidos no mês.')


def pontos(cx, titulo, sub, itens, resumo, cores):
    s = cx.slide(titulo)
    cx.subtitulo(s, sub)
    y = 2.15
    rh = 0.8
    for k, it in enumerate(itens[:5]):
        cx.badge(s, cx.x0, y + k * rh + 0.02, k + 1, cores[k % len(cores)])
        cx.texto(s, cx.x0 + 0.6, y + k * rh, cx.cw - 0.6, rh - 0.05,
                 [[(it['titulo'], 15, True, cx.cor['escura'])], [(it.get('texto', ''), 13, False, cx.cor['texto_secundario'])]])
    if resumo:
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx.x0), Inches(y + len(itens[:5]) * rh + 0.15), Inches(cx.cw), Inches(0.6))
        b.adjustments[0] = 0.15
        b.fill.solid()
        b.fill.fore_color.rgb = cx.cor['card']
        b.line.fill.background()
        b.shadow.inherit = False
        tf = b.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.18)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        for t, ng in [('Resumo: ', True), (resumo, False)]:
            r = p.add_run()
            r.text = t
            r.font.size = Pt(12)
            r.font.bold = ng
            r.font.color.rgb = cx.cor['escura']
    return s


def conclusao_resultado(cx, K):
    tx = cx.d.get('textos', {})
    itens = tx.get('resultado_conclusao')
    M = K['M']
    if not itens:
        itens = []
        for f in cx.d['frentes']:
            v = f['_fat']
            prim = next((i for i, x in enumerate(v) if x), None)
            if prim is None:
                continue
            dv = variacao(v[-1], v[prim])
            dm = variacao(v[-1], v[-2]) if M > 1 else None
            itens.append({'titulo': f"{f['nome']}: {('+' if (dv or 0) > 0 else '')}{pct(dv) if dv is not None else '-'} desde {MESES[prim]}",
                          'texto': f"{MESES[M - 1]}: {brl(v[-1], 0)}" + (f", {('+' if dm > 0 else '')}{pct(dm)} sobre {MESES[M - 2]}." if dm is not None else '.')})
    pontos(cx, 'Resultado: conclusão', f'Principais leituras de janeiro a {MESES_LONGOS[M - 1].lower()}', itens,
           tx.get('resultado_resumo'), [cx.cor['primaria'], cx.cor['positivo'], cx.cor['alerta'], cx.cor['escura']])


def intro_composicao(cx, K):
    s = cx.slide('Composição: introdução')
    M = K['M']
    cx.subtitulo(s, f"Para onde foi a receita de {MESES_LONGOS[M - 1].lower()} de {cx.d['ano']}")
    R, D, L = K['receita'], K['despesa'], K['lucro']
    cx.cards(s, [('Receita', brl(R, 0), f"{MESES[M - 1]}/{str(cx.d['ano'])[2:]}", cx.cor['primaria']),
                 ('Despesa total', brl(D, 0), pct(D / R) + ' da receita', cx.cor['escura']),
                 ('Lucro', brl(L, 0), pct(L / R) + ' da receita', cx.cor['positivo'] if L >= 0 else cx.cor['negativo'])])
    frase = cx.d.get('textos', {}).get('intro_composicao') or 'Como a receita do mês foi consumida: visão sintética, analítica, curva ABC das despesas, ticket médio e DRE.'
    cx.texto(s, cx.x0, 3.55, cx.cw, 1.5, [[(frase, 16, False, cx.cor['escura'])]])


def barras_h(cx, s, itens, cores, total, y, h, centavos=False):
    cd = CategoryChartData()
    cd.categories = [n for n, _ in itens]
    cd.add_series('Valor', [v for _, v in itens])
    gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(cx.x0 - 0.14), Inches(y), Inches(cx.cw + 0.1), Inches(h), cd)
    ch = gf.chart
    ch.has_legend = False
    ch.has_title = False
    ch.font.size = Pt(10)
    ch.font.color.rgb = cx.cor['escura']
    pl = ch.plots[0]
    pl.gap_width = 45
    pl.vary_by_categories = False
    ca = ch.category_axis
    ca.reverse_order = True
    ca.format.line.color.rgb = cx.cor['grade']
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    va.minimum_scale = 0
    va.maximum_scale = max(max(v for _, v in itens), 1) * 1.45
    ser = pl.series[0]
    for i, (n, v) in enumerate(itens):
        pt = ser.points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = cores[i]
        dl = pt.data_label
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.text_frame.word_wrap = False
        q = dl.text_frame.paragraphs[0]
        r = q.add_run()
        r.text = brl(v, 2 if centavos else 0)
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = cx.cor['escura']
        r = q.add_run()
        r.text = '  ' + pct(v / total)
        r.font.size = Pt(10)
        r.font.color.rgb = cx.cor['texto_secundario']


def legenda_grupos(cx, s, grupos, total, y=2.02):
    x = cx.x0
    for nome, val, cor in grupos:
        lab = f'{nome}  {pct(val / total)}'
        w = 0.3 + 0.068 * len(lab)
        ch = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.06), Inches(0.16), Inches(0.16))
        ch.fill.solid()
        ch.fill.fore_color.rgb = cor
        ch.line.fill.background()
        ch.shadow.inherit = False
        cx.texto(s, x + 0.24, y, w, 0.3, [[(nome + '  ', 10, True, cx.cor['escura']), (pct(val / total), 10, False, cx.cor['texto_secundario'])]])
        x += w + 0.1


def sintetico(cx, K):
    sint = cx.d.get('sintetico')
    if not sint:
        return
    D = K['despesa']
    cor_g = {g['nome']: cx.cor.get(g.get('cor', 'escura'), cx.cor['escura']) for g in cx.d['despesas']['grupos']}
    itens = sorted(sint, key=lambda x: -x['valor'])
    s = cx.slide('Sintético: barras')
    cx.subtitulo(s, f'Despesa por conta, agrupada por categoria, total de {brl(D, 0)}')
    legenda_grupos(cx, s, [(g['nome'], g['_total'], cor_g[g['nome']]) for g in cx.d['despesas']['grupos']], D)
    barras_h(cx, s, [(i['nome'], i['valor']) for i in itens], [cor_g.get(i['grupo'], cx.cor['escura']) for i in itens], D, 2.35, 4.1)
    if cx.d.get('textos', {}).get('nota_sintetico'):
        cx.rodape(s, cx.d['textos']['nota_sintetico'])


def analitico(cx, K):
    R = K['receita']
    for g in cx.d['despesas']['grupos']:
        cor = cx.cor.get(g.get('cor', 'escura'), cx.cor['escura'])
        itens = sorted([(c['nome'], float(c['valor'])) for c in g['contas']], key=lambda x: -x[1])
        partes = [itens[i:i + 15] for i in range(0, len(itens), 15)]
        for k, parte in enumerate(partes):
            nome_curto = g.get('nome_curto', g['nome'])
            s = cx.slide(f'Analítico: {nome_curto}' + (f' ({k + 1}/{len(partes)})' if len(partes) > 1 else ''))
            cx.texto(s, cx.x0, cx.y_sub, cx.cw, 0.4, [[(g['nome'] + '  ', 14, True, cx.cor['escura']), (brl(g['_total']) + '  ', 14, True, cx.cor['escura']),
                                                       (f'{pct(g["_total"] / R)} da receita de {brl(R)}', 14, False, cx.cor['texto_secundario'])]])
            n = len(parte)
            h = min(4.55, max(3.0, 0.42 * n + 0.6))
            barras_h(cx, s, parte, [cor] * n, R, 2.05, h, centavos=True)
            cx.rodape(s, '% sobre a receita total do mês.')


def curva_abc(cx, K):
    D = K['despesa']
    contas = sorted([(n, v) for _, n, v in K['contas'] if v > 0], key=lambda x: -x[1])
    acc = 0
    R = []
    for k, (n, v) in enumerate(contas, 1):
        ant = acc
        acc += v / D
        cl = 'A' if ant < 0.80 else ('B' if ant < 0.95 else 'C')
        R.append((k, n, v, v / D, acc, cl))
    G = {c: [r for r in R if r[5] == c] for c in 'ABC'}
    CC = {'A': cx.cor['negativo'], 'B': cx.cor['alerta'], 'C': cx.cor['positivo']}
    CT = {'A': rgb('FBEEEC'), 'B': rgb('FCF4E8'), 'C': rgb('ECF6F1')}
    s = cx.slide('Curva ABC das despesas')
    cx.subtitulo(s, f'{len(R)} contas de despesa do mês, ordenadas da maior para a menor (total {brl(D)})')
    lab = {'A': 'Classe A: alto impacto', 'B': 'Classe B: impacto médio', 'C': 'Classe C: baixo impacto'}
    w = (cx.cw - 0.4) / 3
    for k, c in enumerate('ABC'):
        val = sum(r[2] for r in G[c])
        cx.card(s, cx.x0 + k * (w + 0.2), 2.0, w, 1.05, lab[c], f'{pct(val / D)} da despesa', f'{len(G[c])} contas · {brl(val, 0)}', CC[c], 16, CT[c])
    cd = CategoryChartData()
    cd.categories = [str(r[0]) for r in R]
    cd.add_series('Valor', [r[2] for r in R])
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(cx.x0 - 0.14), Inches(3.2), Inches(cx.cw + 0.1), Inches(3.5), cd)
    ch = gf.chart
    ch.has_legend = False
    ch.has_title = False
    ch.font.size = Pt(9)
    ch.font.color.rgb = cx.cor['texto_secundario']
    pl = ch.plots[0]
    pl.gap_width = 35
    for i, r in enumerate(R):
        pt = pl.series[0].points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = CC[r[5]]
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = cx.cor['grade']
    va.format.line.fill.background()
    va.tick_labels.number_format = '#,##0," mil"'
    va.tick_labels.number_format_is_linked = False
    va.minimum_scale = 0
    va.maximum_scale = R[0][2] * 1.1
    _linha_acumulada(ch, R, [len(G['A']) - 1, len(G['A']) + len(G['B']) - 1], cx.cor_hex)
    s.notes_slide.notes_text_frame.text = f"Curva ABC: {len(G['A'])} contas (classe A) concentram {pct(sum(r[2] for r in G['A']) / D)} da despesa."
    # tabela de contas
    por_col = 14
    blocos = [R[i:i + por_col * 2] for i in range(0, len(R), por_col * 2)]
    for bi, bloco in enumerate(blocos):
        s = cx.slide('Curva ABC: contas' + (f' ({bi + 1}/{len(blocos)})' if len(blocos) > 1 else ''))
        cx.subtitulo(s, 'Número no gráfico, valor, percentual da despesa, percentual acumulado e classe de cada conta')
        col_w = (cx.cw - 0.1) / 2
        larg = [0.28, col_w - 2.76, 0.98, 0.58, 0.64, 0.28]
        for ci, parte in enumerate([bloco[:por_col], bloco[por_col:]]):
            if not parte:
                continue
            rows = [['#', 'Conta', 'Valor', '%', 'Acum.', 'Cl.']]
            fundos = [cx.cor['escura']]
            cores = [None]
            for k, n, v, p, a, c in parte:
                rows.append([str(k), n, brl(v), pct(p), pct(a), c])
                fundos.append([CC[c], CT[c], CT[c], CT[c], CT[c], CC[c]])
                cores.append([cx.cor['branco'], None, None, None, None, cx.cor['branco']])
            cx.tabela(s, cx.x0 + ci * (col_w + 0.1), 2.0, larg, rows, fundos,
                      alinh=[PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER],
                      alt=0.3, tam=9, cores_texto=cores, margem=0.04)
        cx.texto(s, cx.x0, cx.y_rod, cx.cw, 0.3, [[('Classe A', 10, True, CC['A']), (': até 80% do valor acumulado   ', 10, False, cx.cor['texto_secundario']),
                                                     ('Classe B', 10, True, CC['B']), (': até 95%   ', 10, False, cx.cor['texto_secundario']),
                                                     ('Classe C', 10, True, CC['C']), (': restante', 10, False, cx.cor['texto_secundario'])]])


def _linha_acumulada(ch, R, cortes, cores):
    def E(tag, **at):
        ns, t = tag.split(':')
        el = etree.Element(f'{{{NS_C if ns == "c" else NS_A}}}{t}')
        for k, v in at.items():
            el.set(k, str(v))
        return el

    def S(p, tag, **at):
        e = E(tag, **at)
        p.append(e)
        return e
    escura = cores['escura']
    cinza = cores['texto_secundario']
    plot = ch._chartSpace.find(f'.//{{{NS_C}}}plotArea')
    bar = plot.find(f'{{{NS_C}}}barChart')
    line = E('c:lineChart')
    S(line, 'c:grouping', val='standard')
    S(line, 'c:varyColors', val='0')
    sr = S(line, 'c:ser')
    S(sr, 'c:idx', val='1')
    S(sr, 'c:order', val='1')
    S(S(sr, 'c:tx'), 'c:v').text = 'Acumulado'
    sp = S(sr, 'c:spPr')
    S(S(S(sp, 'a:ln', w='28575'), 'a:solidFill'), 'a:srgbClr', val=escura)
    mk = S(sr, 'c:marker')
    S(mk, 'c:symbol', val='circle')
    S(mk, 'c:size', val='5')
    S(S(S(mk, 'c:spPr'), 'a:solidFill'), 'a:srgbClr', val=escura)
    dls = S(sr, 'c:dLbls')
    for ci in cortes:
        if ci < 0:
            continue
        d = S(dls, 'c:dLbl')
        S(d, 'c:idx', val=ci)
        tx = S(d, 'c:txPr')
        S(tx, 'a:bodyPr')
        S(tx, 'a:lstStyle')
        pp = S(tx, 'a:p')
        dr = S(S(pp, 'a:pPr'), 'a:defRPr', sz='1000', b='1')
        S(S(dr, 'a:solidFill'), 'a:srgbClr', val=escura)
        S(pp, 'a:endParaRPr', lang='pt-BR')
        S(d, 'c:dLblPos', val='t')
        for tg, vv in [('showLegendKey', 0), ('showVal', 1), ('showCatName', 0), ('showSerName', 0), ('showPercent', 0), ('showBubbleSize', 0)]:
            S(d, 'c:' + tg, val=vv)
    S(dls, 'c:numFmt', formatCode='0.00%', sourceLinked='0')
    for tg, vv in [('showLegendKey', 0), ('showVal', 0), ('showCatName', 0), ('showSerName', 0), ('showPercent', 0), ('showBubbleSize', 0)]:
        S(dls, 'c:' + tg, val=vv)
    sl = S(S(sr, 'c:cat'), 'c:strLit')
    S(sl, 'c:ptCount', val=len(R))
    for i, r in enumerate(R):
        S(S(sl, 'c:pt', idx=i), 'c:v').text = str(r[0])
    nl = S(S(sr, 'c:val'), 'c:numLit')
    S(nl, 'c:formatCode').text = '0.00%'
    S(nl, 'c:ptCount', val=len(R))
    for i, r in enumerate(R):
        S(S(nl, 'c:pt', idx=i), 'c:v').text = f'{r[4]:.6f}'
    S(sr, 'c:smooth', val='0')
    S(line, 'c:marker', val='1')
    S(line, 'c:axId', val='60000001')
    S(line, 'c:axId', val='60000002')
    bar.addnext(line)
    ult = plot.findall(f'{{{NS_C}}}valAx')[-1]
    cat2 = E('c:catAx')
    S(cat2, 'c:axId', val='60000001')
    S(S(cat2, 'c:scaling'), 'c:orientation', val='minMax')
    for tg, vv in [('delete', 1), ('axPos', 'b'), ('majorTickMark', 'none'), ('minorTickMark', 'none'), ('tickLblPos', 'nextTo'),
                   ('crossAx', '60000002'), ('crosses', 'autoZero'), ('auto', 1), ('lblAlgn', 'ctr'), ('lblOffset', 100), ('noMultiLvlLbl', 0)]:
        S(cat2, 'c:' + tg, val=vv)
    val2 = E('c:valAx')
    S(val2, 'c:axId', val='60000002')
    sc = S(val2, 'c:scaling')
    S(sc, 'c:orientation', val='minMax')
    S(sc, 'c:max', val='1.2')
    S(sc, 'c:min', val='0')
    S(val2, 'c:delete', val='0')
    S(val2, 'c:axPos', val='r')
    S(val2, 'c:numFmt', formatCode='0%', sourceLinked='0')
    S(val2, 'c:majorTickMark', val='none')
    S(val2, 'c:minorTickMark', val='none')
    S(val2, 'c:tickLblPos', val='nextTo')
    S(S(S(val2, 'c:spPr'), 'a:ln'), 'a:noFill')
    tx = S(val2, 'c:txPr')
    S(tx, 'a:bodyPr')
    S(tx, 'a:lstStyle')
    pp = S(tx, 'a:p')
    dr = S(S(pp, 'a:pPr'), 'a:defRPr', sz='900')
    S(S(dr, 'a:solidFill'), 'a:srgbClr', val=cinza)
    S(pp, 'a:endParaRPr', lang='pt-BR')
    S(val2, 'c:crossAx', val='60000001')
    S(val2, 'c:crosses', val='max')
    S(val2, 'c:crossBetween', val='between')
    S(val2, 'c:majorUnit', val='0.2')
    ult.addnext(cat2)
    cat2.addnext(val2)


def ticket_custo(cx, K):
    tc = cx.d.get('ticket_custo')
    if not tc:
        return
    P = tc['base_pacientes']
    cats = tc['categorias']
    T = sum(c['valor'] for c in cats)
    rot = tc.get('rotulo_base', 'pacientes')
    s = cx.slide(tc.get('titulo', 'Ticket médio por paciente'))
    cx.subtitulo(s, tc.get('subtitulo', f'Custos do mês divididos pelos {P} {rot}'))
    paleta = [cx.cor['primaria'], cx.cor['positivo'], cx.cor['alerta'], cx.cor['neutro']]
    itens = [(c['nome'], brl(c['valor'] / P), f"{brl(c['valor'])} no mês", paleta[i % 4]) for i, c in enumerate(cats[:4])]
    itens.append(('Ticket total', brl(T / P), f'{brl(T)} no mês', cx.cor['escura']))
    cx.cards(s, itens)
    rows = [['Categoria', 'Total do mês', 'Por paciente', '% do ticket']]
    fundos = [cx.cor['escura']]
    for c in cats:
        rows.append([c['nome'], brl(c['valor']), brl(c['valor'] / P), pct(c['valor'] / T)])
        fundos.append(cx.cor['branco'])
    rows.append(['Total', brl(T), brl(T / P), '100,00%'])
    fundos.append(cx.cor['card'])
    base = tc.get('base_por_frente')
    lw = cx.cw * (0.66 if base else 1.0)
    alt = 0.42
    cx.tabela(s, cx.x0, 3.5, [lw * 0.36, lw * 0.23, lw * 0.22, lw * 0.19], rows, fundos, alt=alt, tam=11, negrito=(len(rows) - 1,))
    if base:
        rows2 = [['Frente', rot.capitalize()]] + [[b['nome'], str(b['pacientes'])] for b in base] + [['Total', str(P)]]
        f2 = [cx.cor['escura']] + [cx.cor['branco']] * len(base) + [cx.cor['card']]
        rw = cx.cw - lw - 0.25
        cx.tabela(s, cx.x0 + lw + 0.25, 3.5, [rw * 0.55, rw * 0.45], rows2, f2, alt=alt, tam=11, negrito=(len(rows2) - 1,))
    cx.rodape(s, f'Ticket = valor do mês ÷ {P} {rot}.')


def dre(cx, K):
    dd = cx.d.get('dre')
    if not dd:
        return
    R = K['receita']
    ded, csp, dop = dd['deducoes'], dd['csp'], dd['despesas_operacionais']
    outros = dd.get('depreciacao', 0) + dd.get('resultado_financeiro', 0)
    ll = R - ded - csp - dop - outros
    C = cx.cor
    linhas = [('Receita Bruta', R, C['primaria']), ('(-) Deduções', ded, C['alerta']), ('Receita Líquida', R - ded, C['primaria']),
              ('(-) CSP', csp, C['alerta']), ('Lucro Bruto', R - ded - csp, C['primaria']), ('(-) Despesas Operacionais', dop, C['alerta'])]
    if outros:
        linhas.append(('(-) Outros', outros, C['alerta']))
    linhas.append(('Lucro Líquido', ll, C['positivo'] if ll >= 0 else C['negativo']))
    s = cx.slide('DRE: barras')
    cx.subtitulo(s, 'Linhas da DRE do mês, em % da receita bruta')
    cd = CategoryChartData()
    cd.categories = [n for n, _, _ in linhas]
    cd.add_series('Valor', [abs(v) for _, v, _ in linhas])
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(cx.x0 - 0.14), Inches(2.1), Inches(cx.cw + 0.1), Inches(4.35), cd)
    ch = gf.chart
    ch.has_legend = False
    ch.has_title = False
    ch.font.size = Pt(10)
    ch.font.color.rgb = C['escura']
    pl = ch.plots[0]
    pl.gap_width = 55
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    va.minimum_scale = 0
    va.maximum_scale = R * 1.18
    for i, (n, v, c) in enumerate(linhas):
        pt = pl.series[0].points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = c
        dl = pt.data_label
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        tf = dl.text_frame
        r = tf.paragraphs[0].add_run()
        r.text = brl(v, 0)
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = C['escura']
        r = tf.add_paragraph().add_run()
        r.text = pct(v / R)
        r.font.size = Pt(10)
        r.font.color.rgb = C['texto_secundario']
    cx.rodape(s, 'Azul: resultados; laranja: deduções, custos e despesas; verde: lucro.')


def conclusao_composicao(cx, K):
    tx = cx.d.get('textos', {})
    itens = tx.get('composicao_conclusao')
    R, L = K['receita'], K['lucro']
    if not itens:
        maior = max(cx.d['despesas']['grupos'], key=lambda g: g['_total'])
        itens = [{'titulo': f'Margem de {pct(L / R)}', 'texto': f"A despesa consome {pct(K['despesa'] / R)} da receita."},
                 {'titulo': f"Maior grupo: {maior['nome']}", 'texto': f"{pct(maior['_total'] / R)} da receita."}]
    pontos(cx, 'Composição: conclusão', 'Principais leituras do mês', itens, tx.get('composicao_resumo'),
           [cx.cor['positivo'], cx.cor['primaria'], cx.cor['alerta'], cx.cor['negativo']])


def swot(cx, K):
    sw = cx.d.get('textos', {}).get('swot')
    if not sw:
        return
    C = cx.cor
    Q = [('Forças', 'Internas, a favor', C['positivo'], rgb('ECF6F1'), sw.get('forcas', [])),
         ('Fraquezas', 'Internas, contra', C['negativo'], rgb('FBEEEC'), sw.get('fraquezas', [])),
         ('Oportunidades', 'Externas, a favor', C['primaria'], rgb('EBF3FA'), sw.get('oportunidades', [])),
         ('Ameaças', 'Externas, contra', C['alerta'], rgb('FCF4E8'), sw.get('ameacas', []))]
    s = cx.slide('Análise SWOT')
    cx.subtitulo(s, sw.get('subtitulo', 'Com base no balancete e no faturamento do período'))
    W = (cx.cw - 0.2) / 2
    H = 2.42
    for k, (t, sub, cor, tint, itens) in enumerate(Q):
        x = cx.x0 + (k % 2) * (W + 0.2)
        y = 1.98 + (k // 2) * (H + 0.15)
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(W), Inches(H))
        b.adjustments[0] = 0.05
        b.fill.solid()
        b.fill.fore_color.rgb = tint
        b.line.fill.background()
        b.shadow.inherit = False
        cx.badge(s, x + 0.18, y + 0.16, 'SWOT'[k], cor)
        cx.texto(s, x + 0.72, y + 0.2, W - 0.9, 0.4, [[(t + '  ', 15, True, cor), (sub, 10, False, C['texto_secundario'])]])
        tb = cx.texto(s, x + 0.22, y + 0.7, W - 0.4, H - 0.8, [[(i, 11, False, C['escura'])] for i in itens[:4]], espaco=3)
        for p in tb.text_frame.paragraphs:
            pPr = p._p.get_or_add_pPr()
            pPr.set('marL', '171450')
            pPr.set('indent', '-171450')
            bc = etree.SubElement(pPr, f'{{{NS_A}}}buClr')
            etree.SubElement(bc, f'{{{NS_A}}}srgbClr').set('val', str(cor))
            etree.SubElement(pPr, f'{{{NS_A}}}buChar').set('char', '•')


def melhorias(cx, K):
    ms = cx.d.get('textos', {}).get('melhorias')
    if not ms:
        return
    paleta = [cx.cor['primaria'], cx.cor['escura'], cx.cor['alerta'], cx.cor['positivo'], cx.cor['negativo'], cx.cor['neutro']]
    grupos = [ms[i:i + 3] for i in range(0, len(ms), 3)]
    for gi, g in enumerate(grupos):
        s = cx.slide('Pontos de melhoria' + (f' ({gi + 1}/{len(grupos)})' if len(grupos) > 1 else ''))
        cx.subtitulo(s, 'Ações para recuperar receita e ampliar a margem')
        w = (cx.cw - 0.5) / 3
        for k, m in enumerate(g):
            x = cx.x0 + k * (w + 0.25)
            b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.1), Inches(w), Inches(3.9))
            b.adjustments[0] = 0.05
            b.fill.solid()
            b.fill.fore_color.rgb = cx.cor['card']
            b.line.fill.background()
            b.shadow.inherit = False
            cx.badge(s, x + 0.2, 2.3, gi * 3 + k + 1, paleta[(gi * 3 + k) % 6], 0.5)
            cx.texto(s, x + 0.2, 3.0, w - 0.4, 0.8, [[(m['titulo'], 14, True, cx.cor['escura'])]])
            cx.texto(s, x + 0.2, 4.0, w - 0.4, 1.9, [[(m.get('texto', ''), 12, False, cx.cor['escura'])]])


# ----------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--dados', required=True)
    ap.add_argument('--saida', required=True)
    ap.add_argument('--template')
    ap.add_argument('--logo')
    a = ap.parse_args()
    with open(a.dados, encoding='utf-8') as f:
        dados = json.load(f)
    cx = Ctx(dados, a.template, a.logo)
    # remove slides que vieram no template
    lst = cx.prs.slides._sldIdLst
    for sid in list(lst):
        cx.prs.part.drop_rel(sid.rId)
        lst.remove(sid)
    K = calcular(dados)
    capa(cx, K)
    intro_resultado(cx, K)
    balancete(cx, K)
    faturamento(cx, K)
    ticket_receita(cx, K)
    conclusao_resultado(cx, K)
    intro_composicao(cx, K)
    sintetico(cx, K)
    analitico(cx, K)
    curva_abc(cx, K)
    ticket_custo(cx, K)
    dre(cx, K)
    conclusao_composicao(cx, K)
    swot(cx, K)
    melhorias(cx, K)
    cx.prs.save(a.saida)
    print(f'OK: {a.saida} ({len(cx.prs.slides)} slides). Receita {brl(K["receita"])}, despesa {brl(K["despesa"])}, lucro {brl(K["lucro"])} ({pct(K["lucro"] / K["receita"])}).')


if __name__ == '__main__':
    main()
