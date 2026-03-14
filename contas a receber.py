"""
Conciliação de Contas a Receber - Planilha Existente
=====================================================
Aplica as regras de conciliação em uma planilha .xlsx já existente,
preservando toda a formatação, dados e estrutura original.

Uso:
    python conciliacao_planilha_existente.py <arquivo.xlsx>
    python conciliacao_planilha_existente.py <arquivo.xlsx> --aba "NomeDaAba"
    python conciliacao_planilha_existente.py <arquivo.xlsx> --sobrescrever

Parâmetros:
    arquivo.xlsx     : Caminho para a planilha existente
    --aba            : Nome da aba (padrão: primeira aba)
    --sobrescrever   : Salva no mesmo arquivo (padrão: cria cópia _conciliado)
"""

import pandas as pd
import sys
import os
import argparse
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

from config import REQUIRED_COLUMNS, ESTILOS_STATUS
from utils import validate_file_path, build_headers_map, validate_required_columns


# ─── Regras de Conciliação ────────────────────────────────────────────────────

def conciliar_grupo(grupo: pd.DataFrame) -> dict:
    """Retorna dicionário {índice: status} para cada linha do grupo."""
    resultado = {}
    idx = grupo.index
    tem_pos = (grupo["Mov"] > 0).any()
    tem_neg = (grupo["Mov"] < 0).any()

    if tem_pos and not tem_neg:
        for i in idx:
            resultado[i] = "em aberto"

    elif tem_neg and not tem_pos:
        for i in idx:
            resultado[i] = "não encontrado"

    elif tem_pos and tem_neg:
        soma = grupo["Mov"].sum()
        status = "conciliado" if soma == 0 else "parcial"
        for i in idx:
            resultado[i] = status

    else:
        # Mov = 0 para todos
        for i in idx:
            resultado[i] = "em aberto"

    return resultado


def aplicar_conciliacao(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["Mov"] = pd.to_numeric(df["Mov"], errors="coerce").fillna(0)
    df["Comp"] = df["Comp"].astype(str).str.strip()
    df["Luc"] = df["Luc"].astype(str).str.strip()

    status_map = {}
    for _, grupo in df.groupby(["Luc", "Comp"]):
        status_map.update(conciliar_grupo(grupo))

    df["STATUS"] = df.index.map(status_map)
    return df


# ─── Formatação Visual ────────────────────────────────────────────────────────


def formatar_celula_status(cell):
    val = str(cell.value).strip().lower() if cell.value else ""
    estilo = ESTILOS_STATUS.get(val)
    if estilo:
        cell.fill = PatternFill("solid", start_color=estilo["bg"])
        cell.font = Font(color=estilo["fg"], bold=True, name="Arial")


def formatar_cabecalho(cell):
    cell.fill = PatternFill("solid", start_color="4472C4")
    cell.font = Font(color="FFFFFF", bold=True, name="Arial")


# ─── Lógica Principal ─────────────────────────────────────────────────────────

def processar(caminho: str, nome_aba: str = None, sobrescrever: bool = False):
    try:
        validate_file_path(caminho)
    except FileNotFoundError as ex:
        print(f"❌ {ex}")
        sys.exit(1)

    print(f"📂 Lendo: {caminho}")

    # Carregar workbook original preservando tudo
    wb = load_workbook(caminho)

    # Selecionar aba
    if nome_aba:
        if nome_aba not in wb.sheetnames:
            print(f"❌ Aba '{nome_aba}' não encontrada. Abas disponíveis: {wb.sheetnames}")
            sys.exit(1)
        ws = wb[nome_aba]
    else:
        ws = wb.active
        nome_aba = ws.title

    print(f"📋 Aba selecionada: '{nome_aba}'")

    # Ler dados com pandas para processamento
    df = pd.read_excel(caminho, sheet_name=nome_aba)

    # Validar colunas obrigatórias
    try:
        validate_required_columns(df.columns, REQUIRED_COLUMNS)
    except ValueError as e:
        print(f"❌ {e}")
        print(f"   Colunas presentes: {list(df.columns)}")
        sys.exit(1)

    print(f"✅ Colunas encontradas: Luc, Comp, Mov")
    print(f"📊 Total de registros: {len(df)}")

    # Aplicar conciliação
    df = aplicar_conciliacao(df)

    # Mapear cabeçalhos da planilha (linha 1 do openpyxl)
    headers = {}
    headers = build_headers_map(ws)

    # Verificar se já existe coluna STATUS, senão criar
    if "STATUS" in headers:
        col_status = headers["STATUS"]
        print(f"🔄 Coluna STATUS encontrada na coluna {get_column_letter(col_status)} — atualizando...")
    else:
        col_status = ws.max_column + 1
        ws.cell(row=1, column=col_status).value = "STATUS"
        print(f"➕ Coluna STATUS criada na coluna {get_column_letter(col_status)}")

    # Formatar cabeçalho STATUS
    formatar_cabecalho(ws.cell(row=1, column=col_status))

    # Escrever STATUS linha a linha (linha 1 = cabeçalho, dados a partir de linha 2)
    for i, status in enumerate(df["STATUS"], start=2):
        cell = ws.cell(row=i, column=col_status)
        cell.value = status
        formatar_celula_status(cell)

    # Ajustar largura da coluna STATUS
    ws.column_dimensions[get_column_letter(col_status)].width = 18

    # Definir caminho de saída
    if sobrescrever:
        caminho_saida = caminho
    else:
        base, ext = os.path.splitext(caminho)
        caminho_saida = f"{base}_conciliado{ext}"

    wb.save(caminho_saida)

    # Resumo final
    resumo = df["STATUS"].value_counts()
    print(f"\n✅ Arquivo salvo em: {caminho_saida}")
    print("\n📊 Resumo da conciliação:")
    for status, qtd in resumo.items():
        icone = {"conciliado": "🟢", "parcial": "🟡", "em aberto": "🔵", "não encontrado": "🔴"}.get(status, "⚪")
        print(f"   {icone} {status}: {qtd} registro(s)")
    print(f"\n   Total: {len(df)} registros processados")


# ─── Entry Point ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Conciliação de Contas a Receber em planilha Excel existente"
    )
    parser.add_argument("arquivo", help="Caminho para o arquivo .xlsx")
    parser.add_argument("--aba", default=None, help="Nome da aba (padrão: primeira aba ativa)")
    parser.add_argument("--sobrescrever", action="store_true",
                        help="Salva no mesmo arquivo (padrão: cria cópia com sufixo _conciliado)")

    args = parser.parse_args()
    processar(args.arquivo, args.aba, args.sobrescrever)