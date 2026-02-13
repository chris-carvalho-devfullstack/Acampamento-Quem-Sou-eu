import os
import re
from docx import Document
from datetime import datetime
import emoji

# Bibliotecas do ReportLab
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4 # Removido o landscape
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ================= CONFIGURAÇÕES VISUAIS =================
ARQUIVO_ENTRADA = "Horario do acampa.docx"
ARQUIVO_IMAGEM = "feed de Retiro para Juventude.jpg"
NOME_SAIDA = "Programacao_Acampamento_Vertical.pdf"

# Cores Modernas
C_FUNDO = colors.Color(0.08, 0.08, 0.08)    # Preto Fundo
C_NEON = colors.Color(0.2, 0.8, 0.2)        # Verde Neon
C_BRANCO = colors.white
C_CINZA_CLARO = colors.Color(0.95, 0.95, 0.95)

# Tenta registrar fontes que suportam Emoji no Windows
try:
    # Segoe UI Emoji é padrão no Windows 10/11 e suporta emojis coloridos/detalhados
    pdfmetrics.registerFont(TTFont('EmojiFont', 'seguiemj.ttf'))
    FONTE_EMOJI = 'EmojiFont'
except:
    try:
        pdfmetrics.registerFont(TTFont('Arial', 'arial.ttf'))
        FONTE_EMOJI = 'Arial'
    except:
        FONTE_EMOJI = 'Helvetica'

# ================= 1. ÍCONES MODERNOS (Emojis) =================
def get_icone(texto):
    """Retorna um emoji moderno baseado na atividade."""
    t = texto.lower()
    
    # Alimentação
    if any(x in t for x in ['café', 'coffee']): return emoji.emojize('☕')
    if any(x in t for x in ['almoço', 'jantar', 'comida', 'refeição']): return emoji.emojize('🍽️')
    if any(x in t for x in ['lanche', 'cantina', 'chazinho']): return emoji.emojize('🍪')
    
    # Espiritual
    if any(x in t for x in ['culto', 'palavra', 'mensagem']): return emoji.emojize('🔥') 
    if any(x in t for x in ['oração', 'intercessão', 'clamor']): return emoji.emojize('🙏')
    if any(x in t for x in ['louvor', 'música', 'adoração']): return emoji.emojize('🎸')
    if any(x in t for x in ['devocional', 'grupo', 'discussão']): return emoji.emojize('📖')
    
    # Lazer/Atividades
    if any(x in t for x in ['lazer', 'esporte', 'futebol']): return emoji.emojize('⚽')
    if any(x in t for x in ['piscina', 'água', 'banho']): return emoji.emojize('🚿')
    if any(x in t for x in ['gincana', 'jogo', 'dinâmica']): return emoji.emojize('🎯')
    
    # Logística/Descanso
    if any(x in t for x in ['dormir', 'quarto', 'silêncio']): return emoji.emojize('🛏️')
    if any(x in t for x in ['acordar', 'bom dia', 'alvorada']): return emoji.emojize('☀️')
    if any(x in t for x in ['boa noite', 'até amanhã']): return emoji.emojize('🌙')
    if any(x in t for x in ['boas-vindas', 'chegada']): return emoji.emojize('👋')
    
    return emoji.emojize('📍') # Padrão

# ================= 2. LEITURA INTELIGENTE (Word) =================
def ler_programacao():
    if not os.path.exists(ARQUIVO_ENTRADA): return None
    try: doc = Document(ARQUIVO_ENTRADA)
    except: return None

    dados = {}
    dia_atual = "GERAL"
    regex_hora = re.compile(r'^\s*(\d{1,2}[:hH.]\d{2})')
    dias_semana = ['SÁBADO', 'DOMINGO', 'SEGUNDA', 'TERÇA', 'QUARTA', 'QUINTA', 'SEXTA']

    def processar(texto):
        nonlocal dia_atual
        texto = texto.strip()
        if not texto: return
        
        # Identificar Dia
        for d in dias_semana:
            if d in texto.upper() and len(texto) < 60:
                dia_atual = texto.upper()
                if dia_atual not in dados: dados[dia_atual] = []
                return

        # Identificar Horário
        match = regex_hora.search(texto)
        if match:
            if dia_atual not in dados: dados[dia_atual] = []
            hora = match.group(1).replace('.', ':').replace('h', ':')
            atv = texto[match.end():].strip()
            atv = re.sub(r'^[-–—\s\.]+', '', atv)
            dados[dia_atual].append((hora, atv))

    for p in doc.paragraphs: processar(p.text)
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                for p in c.paragraphs: processar(p.text)

    return {k: v for k, v in dados.items() if v}

# ================= 3. LAYOUT VERTICAL =================
def background_template(canvas, doc):
    canvas.saveState()
    # MUDANÇA: Usa A4 direto (Vertical)
    w, h = A4 
    
    # Cabeçalho Escuro
    h_top = 2.8 * cm
    canvas.setFillColor(C_FUNDO)
    canvas.rect(0, h - h_top, w, h_top, fill=1, stroke=0)
    
    # Barra Neon
    canvas.setFillColor(C_NEON)
    canvas.rect(0, h - h_top - 0.15*cm, w, 0.15*cm, fill=1, stroke=0)
    
    # Títulos
    canvas.setFont("Helvetica-Bold", 24) # Fonte um pouco menor para caber na vertical
    canvas.setFillColor(colors.white)
    canvas.drawString(1.0*cm, h - 1.4*cm, "PROGRAMAÇÃO OFICIAL")
    
    canvas.setFont("Helvetica", 11)
    canvas.setFillColor(C_NEON)
    canvas.drawString(1.0*cm, h - 2.1*cm, "RETIRO QUEM SOU EU? | 2026")

    # Logo
    if os.path.exists(ARQUIVO_IMAGEM):
        try:
            sz = 2.0 * cm
            x, y = w - 1.2*cm - sz, h - 2.4*cm
            canvas.setFillColor(colors.white)
            canvas.rect(x-2, y-2, sz+4, sz+4, fill=1, stroke=0)
            canvas.drawImage(ARQUIVO_IMAGEM, x, y, width=sz, height=sz, preserveAspectRatio=True, mask='auto')
        except: pass

    # Rodapé Discreto
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.gray)
    canvas.drawRightString(w - 1.0*cm, 0.7*cm, f"Gerado em {datetime.now().strftime('%d/%m')} | Página {doc.page}")
    canvas.restoreState()

# ================= 4. DIAGRAMAÇÃO (VERTICAL) =================
def gerar_pdf(dados):
    print("Gerando PDF Vertical com ícones modernos...")
    
    # MUDANÇA: PageSize A4 (Vertical)
    doc = SimpleDocTemplate(
        NOME_SAIDA, pagesize=A4,
        rightMargin=1.0*cm, leftMargin=1.0*cm,
        topMargin=3.5*cm, bottomMargin=1.2*cm
    )
    
    elementos = []
    styles = getSampleStyleSheet()

    # Estilos de Texto
    style_dia = ParagraphStyle('D', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, 
                               textColor=C_FUNDO, alignment=TA_CENTER, spaceAfter=15,
                               backColor=C_NEON, borderPadding=8, borderRadius=5)
    
    style_hora = ParagraphStyle('H', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=12, 
                                alignment=TA_CENTER, textColor=C_FUNDO)
    
    # Estilo do Ícone (Usa a fonte Emoji)
    style_icon = ParagraphStyle('I', parent=styles['Normal'], fontName=FONTE_EMOJI, fontSize=16, 
                                alignment=TA_CENTER)
    
    style_atv = ParagraphStyle('A', parent=styles['Normal'], fontName='Helvetica', fontSize=12, leading=14)

    # Ordenar dias
    chaves_dias = list(dados.keys())

    for i, dia in enumerate(chaves_dias):
        itens = dados[dia]
        
        # 1. Título do Dia
        elementos.append(Paragraph(dia, style_dia))
        
        # 2. Tabela de Atividades
        tbl_data = []
        for hora, atv in itens:
            icone = get_icone(atv)
            # Cria a linha: [Hora, Ícone, Descrição]
            tbl_data.append([
                Paragraph(hora, style_hora),
                Paragraph(icone, style_icon),
                Paragraph(atv, style_atv)
            ])
            
        # MUDANÇA: Cálculo de Largura baseado no A4 vertical (A4[0])
        w_total = A4[0] - 2.2*cm
        # Colunas: Hora, Ícone, Texto (ajustado para vertical)
        w_col = [2.5*cm, 1.5*cm, w_total - 4.0*cm]
        
        t = Table(tbl_data, colWidths=w_col)

        # Estilo Zebrado e Limpo
        ts = TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('ALIGN', (0,0), (1,-1), 'CENTER'), # Hora e Icone centralizados
            ('LEFTPADDING', (2,0), (2,-1), 8),  # Espaço para o texto
            ('BOTTOMPADDING', (0,0), (-1,-1), 8),
            ('TOPPADDING', (0,0), (-1,-1), 8),
            ('LINEBELOW', (0,0), (-1,-1), 0.5, colors.lightgrey),
        ])
        
        # Zebrado
        for row_idx in range(len(tbl_data)):
            if row_idx % 2 == 0:
                ts.add('BACKGROUND', (0, row_idx), (-1, row_idx), C_CINZA_CLARO)
                
        t.setStyle(ts)
        elementos.append(t)
        
        # Quebra de página (exceto no último dia)
        if i < len(chaves_dias) - 1:
            elementos.append(PageBreak())

    try:
        doc.build(elementos, onFirstPage=background_template, onLaterPages=background_template)
        print(f"SUCESSO! '{NOME_SAIDA}' criado.")
    except Exception as e:
        print(f"Erro: {e}")

if __name__ == "__main__":
    d = ler_programacao()
    if d: gerar_pdf(d)
    else: print("Erro na leitura dos dados.")