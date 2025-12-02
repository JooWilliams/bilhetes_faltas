import pandas as pd
from fpdf import FPDF
import math
import os
from datetime import datetime
import tkinter as tk
from tkinter import messagebox

# Criar estrutura de pastas se não existir
if not os.path.exists("planilhas"):
    os.makedirs("planilhas")
    print("Pasta 'planilhas' criada. Coloque seu arquivo 'excel' dentro dela.")

if not os.path.exists("bilhetes"):
    os.makedirs("bilhetes")
    print("Pasta 'bilhetes' criada.")

# Caminhos dos arquivos
pasta_planilhas = "planilhas"
pasta_saida = "bilhetes"

# Procurar arquivos .xlsx
arquivos_xlsx = [f for f in os.listdir(pasta_planilhas) if f.lower().endswith('.xlsx')]

if not arquivos_xlsx:
    print(f"ERRO: Nenhum arquivo .xlsx encontrado na pasta '{pasta_planilhas}'")
    raise SystemExit(1)

# Pega o primeiro arquivo encontrado
caminho_planilha = os.path.join(pasta_planilhas, arquivos_xlsx[0])
print(f"Usando o arquivo: {caminho_planilha}")

# Leitura da planilha
try:
    df = pd.read_excel(caminho_planilha, engine="openpyxl")
    print("Planilha carregada com sucesso!")
except Exception as e:
    print(f"ERRO ao ler a planilha: {e}")
    raise SystemExit(1)

# Verificação de datas inválidas
datas_invalidas = []
for idx, data in enumerate(df["Última Falta"]):
    try:
        df.at[idx, "Última Falta"] = pd.to_datetime(data, dayfirst=True, errors="raise")
    except Exception as e:
        datas_invalidas.append((idx, data, str(e)))

# Remover linhas com datas inválidas
if datas_invalidas:
    print("Foram encontradas datas inválidas nas seguintes linhas:")
    for idx, valor, erro in datas_invalidas:
        print(f"  - Linha {idx+2} (valor: '{valor}') -> ERRO: {erro}")
    df = df.drop(index=[idx for idx, _, _ in datas_invalidas]).reset_index(drop=True)
    print(f"{len(datas_invalidas)} linha(s) removida(s) devido a erro de data.")

# Se 'Convênio' tiver nulos, preencher com string vazia para evitar erros nas buscas
if "Plano" in df.columns:
    df["Plano"] = df["Plano"].fillna("")

if df.empty:
    print("ERRO: Após remover datas inválidas, não há registros para processar.")
    raise SystemExit(1)


def format_data(row):
    try:
        data = pd.to_datetime(row["Última Falta"], dayfirst=True, errors="coerce")
    except Exception:
        data = None

    data_formatada = data.strftime('%d/%m/%Y') if pd.notnull(data) else "DATA INVÁLIDA"

    return {
        "paciente": row["Nome Paciente"],
        "convenio": row["Plano"],
        "data": data_formatada,
        "motivo": row["Status Elegibilidade"]
    }

# Classe para gerar o PDF com layout específico
class BilhetePDF(FPDF):
    def __init__(self):
        super().__init__()
        self.set_margins(20, 15, 20)  # Margens: esquerda, topo, direita

    def header(self):
        pass

    def footer(self):
        pass

    def bilhete_bradesco(self, dados):
        # Nome do paciente - Negrito
        self.set_font("Times", "B", 12)
        self.cell(0, 8, dados['paciente'], ln=True, align='L')
        self.ln(2)

        # Convênio
        self.set_font("Times", "", 11)
        self.cell(0, 6, "BRADESCO SAÚDE", ln=True, align='L')
        self.ln(3)

        # Texto principal
        self.set_font("Times", "", 11)
        texto_principal = (
            f"De acordo com os registros do Hipo Saúde, o paciente não compareceu à(s) "
            f"sessão(ões) de {dados['data']} (Status elegibilidade: {dados['motivo']})."
        )

        self.write(5, texto_principal)

        self.set_font("Times", "B", 11)
        self.write(5, " Senhor(a) recepcionista, ")

        self.set_font("Times", "", 11)
        self.write(5, "favor gerar o")

        self.set_font("Times", "B", 11)
        self.write(5, " token ")

        self.set_font("Times", "", 11)
        self.write(5, "e colher a ")

        self.set_font("Times", "B", 11)
        self.write(5, "assinatura")

        self.set_font("Times", "", 11)
        self.write(5, " relativa à falta na próxima sessão.")
        self.ln(10)

        # Linha separadora pontilhada
        self.draw_dotted_line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(6)

        self.set_font("Times", "B", 11)
        self.cell(27, 6, "Token gerado?", align='L')

        self.set_font("Times", "", 11)
        self.cell(8, 6, "Sim", align='L')
        self.cell(8, 6, "(   )", align='L')
        self.cell(8, 6, "Não", align='L')
        self.cell(8, 6, "(   )", align='L')
        self.ln(8)

        self.write(6, "Motivo (apenas se a resposta anterior for não):   ")

        x_inicio = self.get_x()
        y = self.get_y()

        self.line(x_inicio, y + 5, x_inicio + 95, y + 5)
        self.ln(13)

        # linhas para motivo
        self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(8)
        self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(8)

        # --------------
        self.draw_dotted_line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(6)

        self.set_font("Times", "B", 11)
        self.cell(27, 6, "Falta assinada?", align='L')

        self.set_font("Times", "", 11)
        self.cell(8, 6, "Sim", align='L')
        self.cell(8, 6, "(   )", align='L')
        self.cell(8, 6, "Não", align='L')
        self.cell(8, 6, "(   )", align='L')
        self.ln(8)

        self.write(6, "Motivo (apenas se a resposta anterior for não):   ")

        x_inicio = self.get_x()
        y = self.get_y()

        self.line(x_inicio, y + 5, x_inicio + 95, y + 5)
        self.ln(13)

        # Primeira linha para motivo da falta assinada
        self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(8)

        # Segunda linha para motivo da falta assinada
        self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(10)

    def bilhete_padrao(self, dados):
        self.set_font("Times", "B", 11)
        self.cell(0, 6, dados['paciente'], ln=True, align='L')
        self.ln(1)

        # Convênio
        self.set_font("Times", "", 11)
        self.cell(0, 6, dados['convenio'], ln=True, align='L')
        self.ln(2)

        # Texto inicial
        self.set_font("Times", "", 11)
        texto_principal = (
            f"De acordo com os registros do Hipo Saúde, o paciente não compareceu à(s) "
            f"sessão(ões) de {dados['data']}. (Status elegibilidade: {dados['motivo']}). "
        )

        self.write(5, texto_principal)

        self.set_font("Times", "B", 11)
        self.write(5, "Senhor(a) recepcionista")

        self.set_font("Times", "", 11)
        self.write(5, ", favor colher a assinatura relativa à falta na próxima sessão.")
        self.ln(10)  # pula uma linha ao final

        # ----------------
        self.draw_dotted_line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(4)

        self.set_font("Times", "B", 11)
        self.cell(27, 5, "Falta assinada?", align='L')

        self.set_font("Times", "", 11)
        self.cell(8, 5, "Sim", align='L')
        self.cell(8, 5, "(   )", align='L')
        self.cell(8, 5, "Não", align='L')
        self.cell(8, 5, "(   )", align='L')
        self.ln(8)

        self.cell(0, 5, "Motivo (apenas se a resposta anterior for não):", ln=True)
        self.ln(6)

        # Linha para motivo
        self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
        self.ln(8)

        # Linhas para assinatura
        for _ in range(3):
            self.line(self.get_x(), self.get_y(), self.get_x() + 170, self.get_y())
            self.ln(8)

    def draw_dotted_line(self, x1, y1, x2, y2):
        """Desenha uma linha pontilhada"""
        self.set_line_width(0.3)
        current_x = x1
        while current_x < x2:
            line_end = min(current_x + 2, x2)
            self.line(current_x, y1, line_end, y1)
            current_x += 4

# Pegar a primeira data da planilha (coluna "Data") para compor o nome do arquivo
primeira_data_valida = pd.to_datetime(df["Última Falta"].iloc[0], dayfirst=True, errors="coerce")
if pd.isna(primeira_data_valida):
    primeira_data_valida = datetime.now()

# Formatação da data
timestamp = primeira_data_valida.strftime("%d-%m-%Y")
nome_arquivo = f"Faltas_{timestamp}.pdf"
caminho_saida = os.path.join(pasta_saida, nome_arquivo)

# Gerar PDF
pdf = BilhetePDF()
pdf.set_auto_page_break(auto=False)

# ---- Separar Bradesco e Outros
mask_bradesco = df["Plano"].astype(str).str.upper().str.contains("BRADESCO", na=False)
df_bradesco = df[mask_bradesco]
outros_df = df[~mask_bradesco]

bradesco_linhas = [format_data(row) for _, row in df_bradesco.iterrows()]
outros_linhas = [format_data(row) for _, row in outros_df.iterrows()]

print(f"Gerando {len(bradesco_linhas)} bilhetes do Bradesco...")
print(f"Gerando {len(outros_linhas)} bilhetes de outros convênios (antes de preencher páginas do Bradesco)...")

# ---- Bradesco: 2 por página. Se sobrar 1 espaço na última página, preencher com 'outros' quando disponível
outros_idx = 0  # apontador do próximo 'outro' disponível para uso
preenchidos_em_bradesco = 0

for i in range(0, len(bradesco_linhas), 2):
    pdf.add_page()

    # Slot 1 da página (sempre existe aqui)
    pdf.set_y(20)
    pdf.bilhete_bradesco(bradesco_linhas[i])

    # Slot 2 da página
    if i + 1 < len(bradesco_linhas):
        # Ainda há Bradesco para o segundo slot
        pdf.set_y(20 + 140)
        pdf.bilhete_bradesco(bradesco_linhas[i + 1])
    else:
        # Faltou Bradesco para completar a página -> tentar preencher com 'outros'
        if outros_idx < len(outros_linhas):
            pdf.set_y(20 + 140)
            pdf.bilhete_padrao(outros_linhas[outros_idx])
            outros_idx += 1
            preenchidos_em_bradesco += 1

if preenchidos_em_bradesco:
    print(f"Usados {preenchidos_em_bradesco} bilhete(s) de outros convênios para completar página(s) do Bradesco.")

# ---- Restante dos 'outros': 3 por página
restantes_outros = outros_linhas[outros_idx:]
print(f"Restaram {len(restantes_outros)} bilhete(s) de outros convênios para paginar em 3 por página.")

for i in range(0, len(restantes_outros), 3):
    pdf.add_page()
    for j in range(3):
        if i + j < len(restantes_outros):
            y_position = 15 + j * 95  # Posição Y para cada bilhete (espaçamento de 95)
            pdf.set_y(y_position)
            pdf.bilhete_padrao(restantes_outros[i + j])

# Salvar
try:
    pdf.output(caminho_saida)
    print("PDF gerado com sucesso!")
    print(f"Arquivo salvo em: {caminho_saida}")
    print(f"Total de bilhetes gerados: {len(bradesco_linhas) + len(outros_linhas)}")
except Exception as e:
    print(f"ERRO ao salvar o PDF: {e}")

# Mostra uma janela com mensagem de arquivo salvo
root = tk.Tk()
root.withdraw()
messagebox.showinfo("Sucesso", f"PDF salvo em:\n{caminho_saida}")
