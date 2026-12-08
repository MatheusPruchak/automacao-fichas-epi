import os, re
from datetime import datetime
import openpyxl
import fitz

BASE = os.path.dirname(os.path.abspath(__file__))
EXCEL = os.path.join(BASE, "arquivos", "funcionarios.xlsx")
MODELO = os.path.join(BASE, "arquivos", "ficha_epi_modelo.pdf")
SAIDA = os.path.join(BASE, "gerados")

MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho",
         "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
def texto(page, x, y, valor, tamanho=9):
    valor = str(valor or "").strip()
    if valor:
        page.insert_text((x, y), valor, fontsize=tamanho,
                         fontname="helv", color=(0, 0, 0))

def nome_seguro(valor):
    # Mantém o nome legível no arquivo e remove apenas caracteres inválidos.
    valor = re.sub(r'[\\/:*?"<>|]+', "", str(valor or "SEM_NOME").strip())
    return re.sub(r"\s+", " ", valor)

def formatar_data(valor):
    if isinstance(valor, datetime):
        return valor.strftime("%d/%m/%Y")
    return str(valor or "").strip()

def gerar(linha, colunas):
    def dado(nome):
        indice = colunas.get(nome.upper())
        return linha[indice] if indice is not None else ""

    doc = fitz.open(MODELO)
    page = doc[0]

    # Campos de identificação deslocados 2 unidades à esquerda no eixo X.
    texto(page, 203, 161, dado("MATRICULA"))
    texto(page, 203, 177, dado("NOME"))
    texto(page, 203, 193, dado("CPF"))
    texto(page, 203, 210, dado("CARGO"), 8.5)
    texto(page, 203, 226, formatar_data(dado("ADMISSÃO")))
    texto(page, 203, 243, dado("POSTO"), 8.5)

    # EPIs: quantidade 06 para cada luva; C.A. em branco
    texto(page, 78, 510, "06", 8.5)
    texto(page, 112, 510, "LUVA AMARELA", 8.5)
    texto(page, 464, 510, dado("LUVA AMARELA"), 8.5)

    texto(page, 78, 524, "06", 8.5)
    texto(page, 112, 524, "LUVA AZUL", 8.5)
    texto(page, 464, 524, dado("LUVA AZUL"), 8.5)

    # Mês mantido na posição aprovada: X=190, Y=654.
    texto(page, 190, 654, MESES[datetime.now().month - 1], 9)

    os.makedirs(SAIDA, exist_ok=True)
    destino = os.path.join(SAIDA, f"Ficha EPI - {nome_seguro(dado('NOME'))}.pdf")
    doc.save(destino, garbage=4, deflate=True)
    doc.close()
    return destino

def main():
    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb.active
    colunas = {str(c.value).strip().upper(): i
               for i, c in enumerate(ws[1]) if c.value is not None}

    obrigatorias = ["POSTO", "MATRICULA", "NOME", "CPF", "CARGO", "ADMISSÃO",
                    "LUVA AMARELA", "LUVA AZUL"]
    faltantes = [c for c in obrigatorias if c not in colunas]
    if faltantes:
        raise ValueError("Colunas ausentes: " + ", ".join(faltantes))

    total = 0
    for linha in ws.iter_rows(min_row=2, values_only=True):
        if not linha[colunas["NOME"]]:
            continue
        print("Gerado:", gerar(linha, colunas))
        total += 1
    print(f"Concluído: {total} ficha(s).")

if __name__ == "__main__":
    main()
