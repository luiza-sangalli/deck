#!/usr/bin/env python3
"""Gera o deck da palestra AI First Enterprise (PPTX — abre nativamente no Keynote)."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── Paleta: inteligência (cyan) vs caos (amber) ──────────────────────────────
BG_DARK = RGBColor(0x0A, 0x0E, 0x1A)
BG_CARD = RGBColor(0x14, 0x1C, 0x2E)
BG_CARD_LIGHT = RGBColor(0x1E, 0x2A, 0x3F)
ACCENT_CYAN = RGBColor(0x22, 0xD3, 0xEE)
ACCENT_CYAN_DIM = RGBColor(0x0E, 0x74, 0x90)
ACCENT_AMBER = RGBColor(0xFB, 0xBF, 0x24)
ACCENT_AMBER_DIM = RGBColor(0x92, 0x40, 0x0E)
ACCENT_RED = RGBColor(0xF8, 0x71, 0x71)
TEXT_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)
TEXT_BODY = RGBColor(0xCB, 0xD5, 0xE1)
TEXT_DIM = RGBColor(0x94, 0xA3, 0xB8)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
FONT = "Helvetica Neue"

SLIDES = [
    {
        "layout": "title",
        "title": "Quando a inteligência\nencontra o caos",
        "subtitle": "Os desafios de ser AI First no enterprise",
        "footer": "Luiza Sangalli",
        "tag": "40 min + Q&A",
    },
    {
        "layout": "section",
        "title": "A pergunta que todo board\nestá fazendo em 2026",
        "subtitle": '"Somos AI First?"',
        "kicker": "Abertura",
    },
    {
        "layout": "poll",
        "question": "Quantos aqui já ouviram\n\"precisamos ser AI First\"\neste ano?",
        "hint": "Levante a mão — sem julgamento",
    },
    {
        "layout": "split",
        "left_title": "O que os headlines prometem",
        "left_items": [
            "10× produtividade em 90 dias",
            "Copilot para todo mundo — segunda-feira",
            "Estratégia AI First aprovada no Q1",
            "O concorrente já lançou",
        ],
        "right_title": "O que encontro no chão de fábrica",
        "right_items": [
            "200 microserviços sem documentação",
            "15 fontes de dados — zero lineage",
            "POC rodando há 8 meses sem owner",
            "Compliance: \"cadê o DPIA desse prompt?\"",
        ],
    },
    {
        "layout": "stat",
        "number": "80%",
        "label": "das iniciativas de IA no enterprise\nmorrem no piloto — nunca chegam à produção",
        "source": "Gartner · McKinsey · sua empresa, provavelmente",
    },
    {
        "layout": "quote",
        "quote": "AI First não é comprar licença de Copilot.\nÉ redesenhar como a organização pensa,\ndecide e entrega valor.",
    },
    {
        "layout": "versus",
        "left_label": "AI Curious",
        "left_items": [
            "Experimenta e posta no LinkedIn",
            "Não mede outcome",
            "POC sem critério de kill",
            "Governança \"depois\"",
        ],
        "right_label": "AI First",
        "right_items": [
            "IA nos fluxos críticos de negócio",
            "Governança antes do 1º prompt",
            "Mata POCs que não escalam",
            "Métricas de valor, não de hype",
        ],
    },
    {
        "layout": "section",
        "title": "O mapa do caos",
        "subtitle": "6 desafios que separam AI First\nde AI Curious",
        "kicker": "Parte 1",
    },
    {
        "layout": "challenge",
        "number": "01",
        "title": "O caos dos dados",
        "tagline": "Garbage in, hallucination out",
        "bullets": [
            "Silos entre áreas — CRM não fala com ERP",
            "Qualidade inconsistente em cada fonte",
            "Data lake que virou data swamp",
            "Sem lineage: ninguém sabe de onde veio a resposta",
        ],
    },
    {
        "layout": "challenge",
        "number": "02",
        "title": "Legacy & arquitetura",
        "tagline": "A IA expõe dívida — não resolve",
        "bullets": [
            "Monolitos que sustentam o faturamento — e ninguém toca",
            "APIs frágeis, timeouts, rate limits esquecidos",
            "Integrar LLM no fluxo ≠ chatbot na intranet",
            "200 microserviços que ninguém documentou",
        ],
    },
    {
        "layout": "challenge",
        "number": "03",
        "title": "Governança & risco",
        "tagline": "Quem assina embaixo quando alucina?",
        "bullets": [
            "LGPD, auditoria, setores regulados — IA não isenta",
            "Shadow AI: GPT pessoal com dados da empresa",
            "Política inexistente ou PDF de 40 páginas ignorado",
            "Hallucination em fluxo crítico = incidente de compliance",
        ],
    },
    {
        "layout": "challenge",
        "number": "04",
        "title": "Cultura & pessoas",
        "tagline": "Tecnologia pronta. Humanos, nem tanto.",
        "bullets": [
            '"A IA vai me substituir?" — medo paralisa adoção',
            "Champions sem patrocínio viram heróis exaustos",
            "Prompt engineer ≠ engenheiro de software",
            "Resistência disfarçada de \"precisamos de mais estudo\"",
        ],
    },
    {
        "layout": "challenge",
        "number": "05",
        "title": "Expectativa vs. entrega",
        "tagline": "Demo impressiona. Produção quebra na segunda.",
        "bullets": [
            "Board quer ROI em trimestre; fine-tuning leva 6 meses",
            "Métricas de vaidade: \"10.000 prompts\" ≠ valor",
            "Vendor prometeu 80% — no dataset deles",
            "Sucesso medido em engajamento, não em economia",
        ],
    },
    {
        "layout": "challenge",
        "number": "06",
        "title": "Escala",
        "tagline": "50 usuários no piloto ≠ 50.000 na segunda-feira",
        "bullets": [
            "Custo de inferência explode silenciosamente",
            "Observabilidade de LLM: logs tradicionais não bastam",
            "Time do POC ≠ time que opera produção",
            "Segunda-feira de manhã é o teste real",
        ],
    },
    {
        "layout": "poll",
        "question": "Quantos têm uma POC de IA\ncom mais de 6 meses\nsem ir para produção?",
        "hint": "Vocês não estão sozinhos",
    },
    {
        "layout": "section",
        "title": "História de trincheira",
        "subtitle": "O piloto que todo mundo aplaudiu\n(e que morreu no quarter seguinte)",
        "kicker": "Parte 2",
    },
    {
        "layout": "content",
        "title": "Anatomia de um fracasso clássico",
        "bullets": [
            "Sponsor executivo empolgado — zero budget de sustentação",
            "Demo com dados limpos que não existem em produção",
            "Integração zero com o workflow real do analista",
            "Sucesso medido em \"engajamento\" — ninguém mediu tempo economizado",
            "→ Reorganização. POC arquivada. Estratégia AI First intacta no slide.",
        ],
        "accent": "amber",
    },
    {
        "layout": "big_text",
        "lines": [
            ("20%", ACCENT_CYAN),
            ("tecnologia", TEXT_MUTED),
            ("80%", ACCENT_AMBER),
            ("organização, dados e coragem", TEXT_MUTED),
        ],
    },
    {
        "layout": "section",
        "title": "O que realmente funciona",
        "subtitle": "Princípios de quem saiu do hype\npara o chão de fábrica",
        "kicker": "Parte 3",
    },
    {
        "layout": "content",
        "title": "5 princípios que sobrevivem ao caos",
        "bullets": [
            "Comece pelo problema de negócio — não pela tecnologia",
            "Governança no dia 1, não depois do incidente",
            "Dados antes de modelos — sempre",
            "Human-in-the-loop onde o risco justifica",
            "Design para matar: critérios claros de go/no-go no piloto",
        ],
        "accent": "cyan",
    },
    {
        "layout": "framework",
        "title": "Framework: Discover → Pilot → Scale → Govern",
        "steps": [
            ("Discover", "Mapeie fluxos, dados, riscos\ne sponsors reais"),
            ("Pilot", "1 caso, métrica clara,\nprazo de 8–12 semanas"),
            ("Scale", "Integração, observabilidade,\ncusto, ownership"),
            ("Govern", "Políticas, auditoria,\nrevisão contínua"),
        ],
    },
    {
        "layout": "content",
        "title": "Anti-patterns — pare agora",
        "bullets": [
            "✕  \"Vamos fazer IA em tudo\" — priorize 1 fluxo crítico",
            "✕  POC eterna sem critério de sucesso",
            "✕  Comprar ferramenta antes de entender o processo",
            "✕  Ignorar compliance até o auditor bater na porta",
            "✕  Vanity metrics em vez de outcome de negócio",
        ],
        "accent": "amber",
    },
    {
        "layout": "content",
        "title": "Métricas que importam",
        "bullets": [
            "Tempo economizado por tarefa (antes vs. depois)",
            "Taxa de acerto em produção — não no lab",
            "Custo por transação / inferência",
            "Adoção sustentada (não pico de curiosidade)",
            "Incidentes de qualidade em fluxos críticos",
        ],
        "accent": "cyan",
    },
    {
        "layout": "cta",
        "title": "3 passos para segunda-feira",
        "steps": [
            ("01", "Inventarie suas POCs", "Quantas têm owner, métrica e prazo?"),
            ("02", "Escolha 1 fluxo crítico", "Com sponsor e dados acessíveis"),
            ("03", "Política de IA em 1 página", "Escreva hoje — não em 6 meses"),
        ],
    },
    {
        "layout": "bio",
        "name": "Luiza Sangalli",
        "role": "[Seu cargo] · [X anos em engenharia / produto / IA]",
        "bio": "Atua na interseção entre engenharia, produto e estratégia de IA — "
        "ajudando organizações a transformar experimentos em capacidades reais. "
        "Practitioner, não consultora de slide.",
        "contact": "@luizasangalli",
    },
    {
        "layout": "title",
        "title": "Inteligência encontra caos.\nQuem organiza o caos, vence.",
        "subtitle": "Obrigada. Vamos conversar?",
        "footer": "@luizasangalli",
        "tag": "Q&A →",
    },
]


# ── Helpers ───────────────────────────────────────────────────────────────────

def set_slide_bg(slide, color=BG_DARK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_accent_bar(slide, color=ACCENT_CYAN, top=Inches(0), height=Inches(0.06), width=None):
    w = width or SLIDE_W
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), top, w, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def add_glow_orb(slide, left, top, size, color, alpha=0.15):
    orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    orb.fill.solid()
    orb.fill.fore_color.rgb = color
    orb.line.fill.background()
    return orb


def add_textbox(slide, left, top, width, height):
    return slide.shapes.add_textbox(left, top, width, height)


def style_paragraph(p, text, size, color, bold=False, align=PP_ALIGN.LEFT, font=FONT):
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font
    p.alignment = align
    return p


def add_slide_number(slide, n, total):
    box = add_textbox(slide, Inches(12.2), Inches(7.05), Inches(1), Inches(0.35))
    style_paragraph(box.text_frame.paragraphs[0], f"{n}/{total}", 11, TEXT_MUTED, align=PP_ALIGN.RIGHT)


def add_kicker(slide, text):
    box = add_textbox(slide, Inches(0.9), Inches(0.45), Inches(4), Inches(0.4))
    style_paragraph(box.text_frame.paragraphs[0], text.upper(), 11, ACCENT_CYAN, bold=True)
    p = box.text_frame.paragraphs[0]
    p.font.character_spacing = Pt(2)


# ── Slide builders ────────────────────────────────────────────────────────────

def add_title_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_glow_orb(slide, Inches(-1.5), Inches(-1), Inches(5), ACCENT_CYAN)
    add_glow_orb(slide, Inches(10), Inches(5), Inches(4), ACCENT_AMBER)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.08))
    add_accent_bar(slide, ACCENT_AMBER, Inches(0), Inches(0.04), width=Inches(6.5))

    box = add_textbox(slide, Inches(0.9), Inches(2.0), Inches(11.5), Inches(3.2))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    style_paragraph(p, data["title"], 46, TEXT_WHITE, bold=True)
    p.line_spacing = 1.1

    p2 = tf.add_paragraph()
    style_paragraph(p2, data.get("subtitle", ""), 24, ACCENT_CYAN)
    p2.space_before = Pt(22)

    if data.get("footer"):
        footer = add_textbox(slide, Inches(0.9), Inches(6.5), Inches(5), Inches(0.5))
        style_paragraph(footer.text_frame.paragraphs[0], data["footer"], 18, TEXT_MUTED)

    if data.get("tag"):
        tag = add_textbox(slide, Inches(10.5), Inches(6.5), Inches(2.3), Inches(0.5))
        style_paragraph(tag.text_frame.paragraphs[0], data["tag"], 14, ACCENT_AMBER, align=PP_ALIGN.RIGHT)


def add_section_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_CARD)
    add_accent_bar(slide, ACCENT_AMBER, Inches(0), Inches(0.07))
    add_glow_orb(slide, Inches(9), Inches(4.5), Inches(3.5), ACCENT_CYAN)

    if data.get("kicker"):
        add_kicker(slide, data["kicker"])

    top = Inches(2.3) if data.get("kicker") else Inches(2.5)
    box = add_textbox(slide, Inches(0.9), top, Inches(11.5), Inches(3.5))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    style_paragraph(p, data["title"], 42, TEXT_WHITE, bold=True, align=PP_ALIGN.CENTER)
    p.alignment = PP_ALIGN.CENTER

    if data.get("subtitle"):
        p2 = tf.add_paragraph()
        style_paragraph(p2, data["subtitle"], 26, ACCENT_CYAN, align=PP_ALIGN.CENTER)
        p2.space_before = Pt(28)
        p2.alignment = PP_ALIGN.CENTER

    add_slide_number(slide, n, total)


def add_poll_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_CARD)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.07))
    add_glow_orb(slide, Inches(5), Inches(1), Inches(6), ACCENT_CYAN)

    label = add_textbox(slide, Inches(0.9), Inches(0.55), Inches(5), Inches(0.5))
    style_paragraph(label.text_frame.paragraphs[0], "INTERAÇÃO", 12, ACCENT_CYAN, bold=True)

    box = add_textbox(slide, Inches(0.9), Inches(1.8), Inches(11.5), Inches(4))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    style_paragraph(p, data["question"], 40, TEXT_WHITE, bold=True, align=PP_ALIGN.CENTER)
    p.line_spacing = 1.2
    p.alignment = PP_ALIGN.CENTER

    if data.get("hint"):
        hint = add_textbox(slide, Inches(0.9), Inches(6.2), Inches(11.5), Inches(0.5))
        style_paragraph(hint.text_frame.paragraphs[0], data["hint"], 18, TEXT_MUTED, align=PP_ALIGN.CENTER)

    add_slide_number(slide, n, total)


def add_split_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)

    mid = Inches(6.666)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.06), width=mid)
    add_accent_bar(slide, ACCENT_AMBER, mid, Inches(0.06), width=mid)

    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, mid - Inches(0.02), Inches(0), Inches(0.04), SLIDE_H)
    divider.fill.solid()
    divider.fill.fore_color.rgb = BG_DARK
    divider.line.fill.background()

    for side, title, items, color, x in [
        ("left", data["left_title"], data["left_items"], ACCENT_CYAN, Inches(0.7)),
        ("right", data["right_title"], data["right_items"], ACCENT_AMBER, Inches(7.0)),
    ]:
        title_box = add_textbox(slide, x, Inches(0.55), Inches(5.8), Inches(1.1))
        style_paragraph(title_box.text_frame.paragraphs[0], title, 24, color, bold=True)

        body = add_textbox(slide, x, Inches(1.8), Inches(5.8), Inches(5.2))
        tf = body.text_frame
        tf.word_wrap = True
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            style_paragraph(p, f"→  {item}", 19, TEXT_BODY)
            p.space_before = Pt(18)

    add_slide_number(slide, n, total)


def add_stat_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_glow_orb(slide, Inches(3), Inches(0.5), Inches(7), ACCENT_AMBER)

    num_box = add_textbox(slide, Inches(0.9), Inches(1.5), Inches(11.5), Inches(2.5))
    style_paragraph(
        num_box.text_frame.paragraphs[0], data["number"], 120, ACCENT_AMBER, bold=True, align=PP_ALIGN.CENTER
    )

    label_box = add_textbox(slide, Inches(1.5), Inches(4.2), Inches(10.3), Inches(1.5))
    tf = label_box.text_frame
    tf.word_wrap = True
    style_paragraph(tf.paragraphs[0], data["label"], 28, TEXT_WHITE, align=PP_ALIGN.CENTER)

    if data.get("source"):
        src = add_textbox(slide, Inches(1.5), Inches(6.3), Inches(10.3), Inches(0.5))
        style_paragraph(src.text_frame.paragraphs[0], data["source"], 14, TEXT_MUTED, align=PP_ALIGN.CENTER)

    add_slide_number(slide, n, total)


def add_content_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    accent = ACCENT_CYAN if data.get("accent") == "cyan" else ACCENT_AMBER
    add_accent_bar(slide, accent)

    title_box = add_textbox(slide, Inches(0.9), Inches(0.55), Inches(11.5), Inches(1.2))
    style_paragraph(title_box.text_frame.paragraphs[0], data["title"], 34, TEXT_WHITE, bold=True)

    body_box = add_textbox(slide, Inches(0.9), Inches(1.85), Inches(11.5), Inches(5))
    tf = body_box.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(data["bullets"]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        color = ACCENT_AMBER if bullet.startswith("→") else TEXT_BODY
        size = 20 if bullet.startswith("→") else 22
        style_paragraph(p, bullet, size, color, bold=bullet.startswith("→"))
        p.space_before = Pt(14)

    add_slide_number(slide, n, total)


def add_quote_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_CARD)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.06))
    add_glow_orb(slide, Inches(-0.5), Inches(5), Inches(3), ACCENT_CYAN)

    mark = add_textbox(slide, Inches(0.7), Inches(1.5), Inches(1.5), Inches(1.5))
    style_paragraph(mark.text_frame.paragraphs[0], "\u201c", 100, ACCENT_CYAN_DIM, bold=True)

    box = add_textbox(slide, Inches(1.2), Inches(2.0), Inches(10.9), Inches(3.8))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    style_paragraph(p, data["quote"], 32, TEXT_WHITE, align=PP_ALIGN.CENTER)
    p.line_spacing = 1.45
    p.alignment = PP_ALIGN.CENTER

    add_slide_number(slide, n, total)


def add_versus_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.06))

    configs = [
        (data["left_label"], data["left_items"], ACCENT_AMBER_DIM, ACCENT_AMBER, Inches(0.7)),
        (data["right_label"], data["right_items"], ACCENT_CYAN_DIM, ACCENT_CYAN, Inches(6.95)),
    ]

    for label, items, border, header_color, x in configs:
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(1.3), Inches(5.9), Inches(5.5))
        card.fill.solid()
        card.fill.fore_color.rgb = BG_CARD
        card.line.color.rgb = border
        card.line.width = Pt(2)

        header = add_textbox(slide, x + Inches(0.3), Inches(1.55), Inches(5.3), Inches(0.7))
        style_paragraph(header.text_frame.paragraphs[0], label, 26, header_color, bold=True, align=PP_ALIGN.CENTER)

        body = add_textbox(slide, x + Inches(0.3), Inches(2.4), Inches(5.3), Inches(4))
        tf = body.text_frame
        tf.word_wrap = True
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            style_paragraph(p, f"•  {item}", 18, TEXT_BODY)
            p.space_before = Pt(14)

    vs = add_textbox(slide, Inches(6.15), Inches(3.5), Inches(1), Inches(0.8))
    style_paragraph(vs.text_frame.paragraphs[0], "vs", 22, TEXT_MUTED, bold=True, align=PP_ALIGN.CENTER)

    add_slide_number(slide, n, total)


def add_challenge_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_accent_bar(slide, ACCENT_AMBER, Inches(0), Inches(0.04))

    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.9), Inches(0.5), Inches(1.15), Inches(0.95)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = ACCENT_AMBER
    badge.line.fill.background()
    badge_tf = badge.text_frame
    badge_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    style_paragraph(badge_tf.paragraphs[0], data["number"], 30, BG_DARK, bold=True, align=PP_ALIGN.CENTER)

    title_box = add_textbox(slide, Inches(2.25), Inches(0.45), Inches(10), Inches(0.75))
    style_paragraph(title_box.text_frame.paragraphs[0], data["title"], 34, TEXT_WHITE, bold=True)

    if data.get("tagline"):
        tag = add_textbox(slide, Inches(2.25), Inches(1.15), Inches(10), Inches(0.5))
        style_paragraph(tag.text_frame.paragraphs[0], data["tagline"], 16, ACCENT_CYAN, bold=True)

    body_box = add_textbox(slide, Inches(0.9), Inches(1.85), Inches(11.5), Inches(5))
    tf = body_box.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(data["bullets"]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        style_paragraph(p, f"→  {bullet}", 21, TEXT_BODY)
        p.space_before = Pt(16)

    add_slide_number(slide, n, total)


def add_big_text_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_CARD)
    add_glow_orb(slide, Inches(4), Inches(2), Inches(5), ACCENT_CYAN)

    y = Inches(1.8)
    for text, color in data["lines"]:
        size = 72 if "%" in text else 28
        box = add_textbox(slide, Inches(0.9), y, Inches(11.5), Inches(1.2 if size > 50 else 0.6))
        style_paragraph(box.text_frame.paragraphs[0], text, size, color, bold=(size > 50), align=PP_ALIGN.CENTER)
        y += Inches(1.1 if size > 50 else 0.55)

    add_slide_number(slide, n, total)


def add_framework_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_accent_bar(slide, ACCENT_CYAN)

    title_box = add_textbox(slide, Inches(0.9), Inches(0.45), Inches(11.5), Inches(1))
    style_paragraph(title_box.text_frame.paragraphs[0], data["title"], 28, TEXT_WHITE, bold=True)

    colors = [ACCENT_CYAN, RGBColor(0x38, 0xBD, 0xF8), ACCENT_AMBER, RGBColor(0xF9, 0x73, 0x16)]
    x_start = Inches(0.65)
    card_w = Inches(2.95)
    gap = Inches(0.22)

    for i, (step, desc) in enumerate(data["steps"]):
        left = x_start + i * (card_w + gap)

        arrow = add_textbox(slide, left - Inches(0.35), Inches(2.1), Inches(0.3), Inches(0.5))
        if i > 0:
            style_paragraph(arrow.text_frame.paragraphs[0], "→", 24, TEXT_MUTED, bold=True)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(1.75), card_w, Inches(5.0))
        card.fill.solid()
        card.fill.fore_color.rgb = BG_CARD
        card.line.color.rgb = colors[i]
        card.line.width = Pt(2.5)

        num = add_textbox(slide, left + Inches(0.15), Inches(1.95), Inches(0.6), Inches(0.4))
        style_paragraph(num.text_frame.paragraphs[0], f"0{i + 1}", 14, colors[i], bold=True)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.22)
        tf.margin_right = Inches(0.22)
        tf.margin_top = Inches(0.55)

        p = tf.paragraphs[0]
        style_paragraph(p, step, 24, colors[i], bold=True, align=PP_ALIGN.CENTER)
        p.alignment = PP_ALIGN.CENTER

        p2 = tf.add_paragraph()
        style_paragraph(p2, desc, 16, TEXT_BODY, align=PP_ALIGN.CENTER)
        p2.space_before = Pt(18)
        p2.alignment = PP_ALIGN.CENTER

    add_slide_number(slide, n, total)


def add_cta_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.07))

    title_box = add_textbox(slide, Inches(0.9), Inches(0.45), Inches(11.5), Inches(0.9))
    style_paragraph(title_box.text_frame.paragraphs[0], data["title"], 34, TEXT_WHITE, bold=True)

    y = Inches(1.6)
    for num, title, desc in data["steps"]:
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.9), y, Inches(11.5), Inches(1.55)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = BG_CARD
        card.line.color.rgb = BG_CARD_LIGHT
        card.line.width = Pt(1)

        badge = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.15), y + Inches(0.35), Inches(0.75), Inches(0.75)
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = ACCENT_CYAN
        badge.line.fill.background()
        style_paragraph(badge.text_frame.paragraphs[0], num, 22, BG_DARK, bold=True, align=PP_ALIGN.CENTER)
        badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

        t = add_textbox(slide, Inches(2.15), y + Inches(0.25), Inches(9.5), Inches(0.5))
        style_paragraph(t.text_frame.paragraphs[0], title, 22, TEXT_WHITE, bold=True)

        d = add_textbox(slide, Inches(2.15), y + Inches(0.75), Inches(9.5), Inches(0.5))
        style_paragraph(d.text_frame.paragraphs[0], desc, 17, TEXT_DIM)

        y += Inches(1.75)

    add_slide_number(slide, n, total)


def add_bio_slide(prs, data, n, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_CARD)
    add_accent_bar(slide, ACCENT_CYAN, Inches(0), Inches(0.06))

    avatar = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.9), Inches(1.8), Inches(2.2), Inches(2.2))
    avatar.fill.solid()
    avatar.fill.fore_color.rgb = BG_CARD_LIGHT
    avatar.line.color.rgb = ACCENT_CYAN
    avatar.line.width = Pt(3)
    initials = add_textbox(slide, Inches(0.9), Inches(2.45), Inches(2.2), Inches(0.9))
    style_paragraph(initials.text_frame.paragraphs[0], "LS", 48, ACCENT_CYAN, bold=True, align=PP_ALIGN.CENTER)

    name_box = add_textbox(slide, Inches(3.5), Inches(1.9), Inches(8.5), Inches(0.7))
    style_paragraph(name_box.text_frame.paragraphs[0], data["name"], 36, TEXT_WHITE, bold=True)

    role_box = add_textbox(slide, Inches(3.5), Inches(2.55), Inches(8.5), Inches(0.5))
    style_paragraph(role_box.text_frame.paragraphs[0], data["role"], 18, ACCENT_CYAN)

    bio_box = add_textbox(slide, Inches(3.5), Inches(3.3), Inches(8.5), Inches(2.5))
    tf = bio_box.text_frame
    tf.word_wrap = True
    style_paragraph(tf.paragraphs[0], data["bio"], 20, TEXT_BODY)
    tf.paragraphs[0].line_spacing = 1.4

    contact = add_textbox(slide, Inches(3.5), Inches(6.0), Inches(8.5), Inches(0.5))
    style_paragraph(contact.text_frame.paragraphs[0], data["contact"], 18, ACCENT_AMBER, bold=True)

    add_slide_number(slide, n, total)


BUILDERS = {
    "title": add_title_slide,
    "section": add_section_slide,
    "poll": add_poll_slide,
    "split": add_split_slide,
    "stat": add_stat_slide,
    "content": add_content_slide,
    "quote": add_quote_slide,
    "versus": add_versus_slide,
    "challenge": add_challenge_slide,
    "big_text": add_big_text_slide,
    "framework": add_framework_slide,
    "cta": add_cta_slide,
    "bio": add_bio_slide,
}


def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    total = len(SLIDES)

    for i, slide_data in enumerate(SLIDES, start=1):
        BUILDERS[slide_data["layout"]](prs, slide_data, i, total)

    out = "/Users/luizasangalli/Dev/DS/palestra-ai-first-enterprise/Quando-a-inteligencia-encontra-o-caos.pptx"
    prs.save(out)
    print(f"✓ Deck gerado: {out}")
    print(f"  {total} slides · abra no Keynote (File → Open) e salve como .key")


if __name__ == "__main__":
    main()
