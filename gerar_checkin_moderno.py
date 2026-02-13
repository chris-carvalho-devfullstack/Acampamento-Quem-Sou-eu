import os
import pandas as pd
from datetime import datetime

# Importações do ReportLab
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm, mm
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

# ================= CONFIGURAÇÕES =================
ARQUIVO_DADOS = "Eventos.xlsx"  
ARQUIVO_IMAGEM = "feed de Retiro para Juventude.jpg"
NOME_SAIDA = "Lista_Checkin_Moderno.pdf"

# Cores (Paleta Neon/Dark)
COR_FUNDO_HEADER = colors.Color(0.08, 0.08, 0.08)  # Preto Suave
COR_DESTAQUE_NEON = colors.Color(0.2, 0.8, 0.2)    # Verde Neon
COR_TEXTO_PRINCIPAL = colors.Color(0.1, 0.1, 0.1)
COR_ZEBRA = colors.Color(0.96, 0.96, 0.96)         # Cinza muito claro

# ================= 1. FUNÇÕES DE DESENHO (TEMPLATE) =================
def desenhar_cabecalho(canvas, doc):
    """
    Desenha o fundo preto, a linha neon e o logo em TODAS as páginas.
    """
    canvas.saveState()
    
    largura_pag, altura_pag = A4
    
    # --- Fundo do Cabeçalho (Retângulo Preto) ---
    altura_header = 3.5 * cm
    canvas.setFillColor(COR_FUNDO_HEADER)
    # Desenha retângulo (x, y, largura, altura)
    canvas.rect(0, altura_pag - altura_header, largura_pag, altura_header, fill=1, stroke=0)
    
    # --- Linha Neon ---
    canvas.setFillColor(COR_DESTAQUE_NEON)
    canvas.rect(0, altura_pag - altura_header - 0.1*cm, largura_pag, 0.15*cm, fill=1, stroke=0)
    
    # --- Título no Cabeçalho ---
    canvas.setFont("Helvetica-Bold", 22)
    canvas.setFillColor(colors.white)
    canvas.drawString(1.5*cm, altura_pag - 1.8*cm, "CHECK-IN")
    
    canvas.setFont("Helvetica", 10)
    canvas.setFillColor(COR_DESTAQUE_NEON)
    canvas.drawString(1.5*cm, altura_pag - 2.4*cm, "LISTA DE PRESENÇA OFICIAL")

    # --- Imagem (Logo) no Canto Direito ---
    if os.path.exists(ARQUIVO_IMAGEM):
        try:
            tamanho_img = 2.5 * cm
            pos_x = largura_pag - 1.5*cm - tamanho_img
            pos_y = altura_pag - 3.0*cm
            
            # Moldura branca atrás da foto
            canvas.setFillColor(colors.white)
            canvas.rect(pos_x - 2, pos_y - 2, tamanho_img + 4, tamanho_img + 4, fill=1, stroke=0)
            
            # Desenha a imagem
            canvas.drawImage(ARQUIVO_IMAGEM, pos_x, pos_y, width=tamanho_img, height=tamanho_img, preserveAspectRatio=True, mask='auto')
        except Exception as e:
            print(f"Aviso: Não foi possível carregar a imagem no header. Erro: {e}")

    # --- Rodapé ---
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.gray)
    texto_rodape = f"Documento gerado em {datetime.now().strftime('%d/%m/%Y')} | Página {doc.page}"
    canvas.drawRightString(largura_pag - 1.5*cm, 1*cm, texto_rodape)
    
    canvas.restoreState()

# ================= 2. CARREGAMENTO DE DADOS =================
def carregar_dados():
    """Lê o Excel ou CSV e trata os dados."""
    df = None
    
    # Tenta ler Excel
    if os.path.exists(ARQUIVO_DADOS):
        try:
            df = pd.read_excel(ARQUIVO_DADOS, header=1)
        except Exception as e:
            print(f"Erro ao ler Excel: {e}")
            
    # Se falhar, tenta ler CSV
    if df is None:
        csv_name = ARQUIVO_DADOS.replace('.xlsx', '.csv')
        if os.path.exists(csv_name):
            try:
                df = pd.read_csv(csv_name, header=1)
            except:
                pass

    if df is None:
        print("ERRO: Nenhum arquivo de dados encontrado.")
        return None

    # Normalizar nomes das colunas (remove espaços extras)
    df.columns = [str(c).strip() for c in df.columns]
    
    # Procurar colunas de interesse
    col_nome = None
    col_cidade = None
    
    for col in df.columns:
        if 'nome' in col.lower(): col_nome = col
        if 'cidade' in col.lower(): col_cidade = col
            
    if not col_nome:
        print("ERRO: Coluna de 'Nome' não encontrada na planilha.")
        return None

    # Filtrar e Limpar
    df = df.dropna(subset=[col_nome])
    
    # Criar lista limpa de dicionários
    lista_final = []
    for _, row in df.iterrows():
        nome = str(row[col_nome]).strip().title()
        cidade = "-"
        if col_cidade and pd.notna(row[col_cidade]):
            cidade = str(row[col_cidade]).strip().title()
            
        lista_final.append({'Nome': nome, 'Cidade': cidade})
        
    # Ordenar por nome
    lista_final.sort(key=lambda x: x['Nome'])
    
    return lista_final

# ================= 3. GERAÇÃO DO PDF =================
def criar_pdf_moderno(dados_lista):
    print("Iniciando criação do PDF...")
    
    # Margem superior alta (topMargin) para não bater no cabeçalho desenhado
    doc = SimpleDocTemplate(
        NOME_SAIDA,
        pagesize=A4,
        rightMargin=1.5*cm, leftMargin=1.5*cm,
        topMargin=4.0*cm, bottomMargin=2*cm
    )
    
    elementos = []
    styles = getSampleStyleSheet()

    # Estilos de Texto para a Tabela
    estilo_nome = ParagraphStyle('NomeP', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10, leading=11, textColor=COR_TEXTO_PRINCIPAL)
    estilo_cidade = ParagraphStyle('CidadeP', parent=styles['Normal'], fontName='Helvetica', fontSize=8, leading=9, textColor=colors.gray)
    estilo_bolinha = ParagraphStyle('Bolinha', parent=styles['Normal'], fontName='Helvetica', fontSize=14, alignment=TA_CENTER, textColor=colors.lightgrey)

    # Cabeçalho da Tabela
    cabecalho = ['#', 'NOME / CIDADE', 'CHECK-IN', 'KIT', 'OBS']
    dados_tabela = [cabecalho]

    # Preencher linhas
    for i, item in enumerate(dados_lista):
        num = str(i + 1)
        
        # Nome e cidade na mesma célula (um em cima do outro)
        p_nome = Paragraph(item['Nome'], estilo_nome)
        p_cidade = Paragraph(item['Cidade'], estilo_cidade)
        
        # Bolinhas para marcar
        bolinha = Paragraph("O", estilo_bolinha)
        quadrado = Paragraph("□", estilo_bolinha)
        linha = Paragraph("_______", estilo_bolinha)
        
        dados_tabela.append([num, [p_nome, p_cidade], bolinha, quadrado, linha])

    # Larguras das colunas
    largura_total = A4[0] - 3*cm
    w_num = 1.0 * cm
    w_check = 2.5 * cm
    w_kit = 2.0 * cm
    w_obs = 3.5 * cm
    w_nome = largura_total - (w_num + w_check + w_kit + w_obs)

    tabela = Table(dados_tabela, colWidths=[w_num, w_nome, w_check, w_kit, w_obs], repeatRows=1)

    # Estilo da Tabela
    style_table = TableStyle([
        # Cabeçalho
        ('BACKGROUND', (0,0), (-1,0), COR_FUNDO_HEADER),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('ALIGN', (0,0), (-1,0), 'CENTER'),
        ('BOTTOMPADDING', (0,0), (-1,0), 8),
        ('TOPPADDING', (0,0), (-1,0), 8),
        
        # Corpo
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ALIGN', (0,1), (0,-1), 'CENTER'), # Nº centralizado
        ('ALIGN', (2,1), (-1,-1), 'CENTER'), # Checks centralizados
        
        # Linhas
        ('LINEBELOW', (0,0), (-1,0), 2, COR_DESTAQUE_NEON),
        ('LINEBELOW', (0,1), (-1,-1), 0.5, colors.lightgrey),
        
        # Espaçamento interno
        ('TOPPADDING', (0,1), (-1,-1), 6),
        ('BOTTOMPADDING', (0,1), (-1,-1), 6),
    ])

    # Efeito Zebra
    for i in range(1, len(dados_tabela)):
        if i % 2 == 0:
            style_table.add('BACKGROUND', (0, i), (-1, i), COR_ZEBRA)

    tabela.setStyle(style_table)
    elementos.append(tabela)

    # Construir PDF passando a função de desenho do cabeçalho
    try:
        doc.build(elementos, onFirstPage=desenhar_cabecalho, onLaterPages=desenhar_cabecalho)
        print(f"\nSUCESSO! Arquivo gerado: {NOME_SAIDA}")
    except PermissionError:
        print(f"\nERRO: O arquivo '{NOME_SAIDA}' está aberto. Feche-o e tente novamente.")
    except Exception as e:
        print(f"\nERRO Inesperado: {e}")

# ================= 4. EXECUÇÃO PRINCIPAL =================
if __name__ == "__main__":
    lista = carregar_dados()
    if lista:
        print(f"Dados carregados. {len(lista)} pessoas encontradas.")
        criar_pdf_moderno(lista)