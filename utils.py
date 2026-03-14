"""Funções utilitárias para leitura de Excel e validação."""

import os
from typing import Dict


def validate_file_path(caminho: str) -> None:
    if not os.path.exists(caminho):
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")


def build_headers_map(ws) -> Dict[str, int]:
    headers = {}
    for cell in ws[1]:
        if cell.value:
            headers[str(cell.value).strip()] = cell.column
    return headers


def validate_required_columns(columns, required):
    faltando = set(required) - set(columns)
    if faltando:
        raise ValueError(f"Colunas obrigatórias não encontradas: {faltando}")
