#!/usr/bin/env python3
"""
Varre planilhas Excel (uma por safra) contendo uma aba por fazenda e extrai
os valores da linha "Rendimento (ton/Ha)" para cada cultura (coluna).

O layout de cada aba não é fixo (posição da linha e do cabeçalho pode mudar
de arquivo para arquivo, e pode haver mais de um bloco "Rendimento (ton/Ha)"
na mesma aba). Por isso a busca é feita por conteúdo, não por endereço fixo
de célula:

  1. Em cada aba, procura toda célula cujo texto normalizado bate com
     "rendimento" + "ton" + "ha" (case/acentuação insensível).
  2. Para cada ocorrência, sobe pelas linhas anteriores até achar a linha de
     cabeçalho mais próxima (a que tem mais células de texto distintas nas
     colunas de dado) — essa linha fornece o nome da cultura de cada coluna.
  3. Lê o valor numérico de cada coluna na linha de rendimento encontrada.

Uso:
    python scripts/extrair_rendimento.py --input <pasta_ou_arquivo.xlsx> \
        [--output rendimento_consolidado.csv] [--min-safra 18/19] [--debug]

Requisitos: pip install openpyxl pandas
"""

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# Linha de rendimento: precisa mencionar "rendimento", "ton" e "ha" juntos,
# para não confundir com outras métricas em R$/ha (Margem Bruta, Frete etc.)
RENDIMENTO_RE = re.compile(r"rendimento.*\bton\b.*\bha\b")

# Quantas células de texto distintas (não numéricas) uma linha precisa ter,
# nas colunas de dado, para ser considerada um cabeçalho de culturas.
MIN_HEADER_SCORE = 2

# Até quantas linhas acima de um match "Rendimento" o script procura pelo
# cabeçalho de culturas correspondente.
MAX_HEADER_LOOKUP = 60


def normalizar(texto) -> str:
    if texto is None:
        return ""
    texto = str(texto)
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"\s+", " ", texto).strip().lower()
    return texto


def eh_numero(valor) -> bool:
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


@dataclass
class Registro:
    arquivo: str
    safra: str
    fazenda: str
    cultura: str
    linha_rendimento: int
    rendimento_ton_ha: float


def build_value_map(ws: Worksheet) -> dict[tuple[int, int], object]:
    """Mapa (linha, coluna) -> valor, resolvendo células mescladas
    (o openpyxl só guarda o valor no canto superior-esquerdo da mesclagem)."""
    value_map: dict[tuple[int, int], object] = {}
    for row in ws.iter_rows():
        for cell in row:
            value_map[(cell.row, cell.column)] = cell.value

    for merged_range in ws.merged_cells.ranges:
        top_left_value = value_map.get((merged_range.min_row, merged_range.min_col))
        for r in range(merged_range.min_row, merged_range.max_row + 1):
            for c in range(merged_range.min_col, merged_range.max_col + 1):
                value_map[(r, c)] = top_left_value

    return value_map


def encontrar_linhas_rendimento(value_map, max_row, max_col) -> list[tuple[int, int]]:
    """Retorna lista de (linha, coluna_do_label) onde o texto bate com o
    padrão de 'Rendimento (ton/Ha)'."""
    achados = []
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            valor = value_map.get((r, c))
            if valor is None or eh_numero(valor):
                continue
            if RENDIMENTO_RE.search(normalizar(valor)):
                achados.append((r, c))
                break  # só precisa do primeiro label na linha
    return achados


def encontrar_cabecalho_culturas(value_map, target_row, label_col, max_col) -> dict[int, str]:
    """Sobe a partir de target_row-1 procurando a linha de cabeçalho mais
    próxima com culturas nas colunas à direita do label."""
    limite = max(1, target_row - MAX_HEADER_LOOKUP)
    for r in range(target_row - 1, limite - 1, -1):
        candidatos: dict[int, str] = {}
        for c in range(label_col + 1, max_col + 1):
            valor = value_map.get((r, c))
            if valor is None or eh_numero(valor):
                continue
            texto = str(valor).strip()
            if texto:
                candidatos[c] = texto
        if len(candidatos) >= MIN_HEADER_SCORE:
            return candidatos
    return {}


def processar_aba(ws: Worksheet, arquivo: str, safra: str, debug: bool) -> list[Registro]:
    registros: list[Registro] = []
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0
    if max_row == 0 or max_col == 0:
        return registros

    value_map = build_value_map(ws)
    ocorrencias = encontrar_linhas_rendimento(value_map, max_row, max_col)

    if not ocorrencias:
        if debug:
            print(f"    [skip] nenhuma linha 'Rendimento (ton/Ha)' encontrada em '{ws.title}'", file=sys.stderr)
        return registros

    for linha, label_col in ocorrencias:
        cabecalho = encontrar_cabecalho_culturas(value_map, linha, label_col, max_col)
        if not cabecalho:
            if debug:
                print(f"    [warn] linha {linha} em '{ws.title}': achei o label mas não achei cabeçalho de culturas", file=sys.stderr)
            continue

        for col, cultura in cabecalho.items():
            valor = value_map.get((linha, col))
            if not eh_numero(valor):
                continue
            registros.append(
                Registro(
                    arquivo=arquivo,
                    safra=safra,
                    fazenda=ws.title,
                    cultura=cultura,
                    linha_rendimento=linha,
                    rendimento_ton_ha=float(valor),
                )
            )

        if debug:
            print(
                f"    [ok] '{ws.title}' linha {linha}: {len(cabecalho)} culturas no cabeçalho, "
                f"{sum(1 for c in cabecalho if eh_numero(value_map.get((linha, c))))} com valor numérico",
                file=sys.stderr,
            )

    return registros


# --- identificação da safra a partir do nome do arquivo ---------------------

SAFRA_4DIGIT_RE = re.compile(r"(?<!\d)(\d{2})(\d{2})(?!\d)")
SAFRA_SEP_RE = re.compile(r"(?<!\d)(\d{2})[-_/](\d{2})(?!\d)")


def extrair_safra_do_nome(nome_arquivo: str, debug: bool) -> tuple[str, int] | None:
    """Tenta achar um padrão tipo '18/19', '1819', '18-19' no nome do arquivo.
    Retorna (label 'AA/BB', ano_inicio 20AA) ou None se não achar nada plausível."""
    candidatos = []
    for regex in (SAFRA_SEP_RE, SAFRA_4DIGIT_RE):
        for m in regex.finditer(nome_arquivo):
            a, b = int(m.group(1)), int(m.group(2))
            consecutivo = (a + 1) % 100 == b
            candidatos.append((consecutivo, a, b))

    if not candidatos:
        return None

    # prioriza pares consecutivos (18,19); se não houver, usa o primeiro achado
    candidatos.sort(key=lambda t: not t[0])
    consecutivo, a, b = candidatos[0]
    if not consecutivo and debug:
        print(f"  [warn] safra não-consecutiva extraída de '{nome_arquivo}': {a:02d}/{b:02d}", file=sys.stderr)

    ano_inicio = 2000 + a
    label = f"{a:02d}/{b:02d}"
    return label, ano_inicio


def parse_min_safra(min_safra: str) -> int:
    m = SAFRA_SEP_RE.search(min_safra) or SAFRA_4DIGIT_RE.search(min_safra)
    if not m:
        raise ValueError(f"Não consegui interpretar --min-safra='{min_safra}'. Use algo como '18/19'.")
    return 2000 + int(m.group(1))


# --- main --------------------------------------------------------------------


def coletar_arquivos(input_path: Path) -> list[Path]:
    if input_path.is_file():
        return [input_path]
    return sorted(p for p in input_path.rglob("*.xlsx") if not p.name.startswith("~$"))


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, help="Pasta com os .xlsx (uma por safra) ou um único arquivo .xlsx")
    parser.add_argument("--output", default="rendimento_consolidado.csv", help="CSV de saída consolidado")
    parser.add_argument("--culturas-output", default="culturas_unicas.csv", help="CSV com a lista de culturas únicas encontradas")
    parser.add_argument("--min-safra", default="18/19", help="Safra mínima a incluir, ex: 18/19 (default)")
    parser.add_argument("--debug", action="store_true", help="Imprime diagnóstico detalhado por aba")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        sys.exit(f"Caminho não encontrado: {input_path}")

    min_ano = parse_min_safra(args.min_safra)
    arquivos = coletar_arquivos(input_path)
    if not arquivos:
        sys.exit(f"Nenhum .xlsx encontrado em {input_path}")

    todos_registros: list[Registro] = []

    for arquivo in arquivos:
        safra_info = extrair_safra_do_nome(arquivo.name, args.debug)
        if safra_info is None:
            print(f"[warn] não consegui identificar a safra pelo nome de '{arquivo.name}' — pulando. "
                  f"Renomeie o arquivo incluindo algo como '18-19' ou ajuste o script.", file=sys.stderr)
            continue
        safra_label, ano_inicio = safra_info
        if ano_inicio < min_ano:
            if args.debug:
                print(f"[skip] {arquivo.name}: safra {safra_label} < mínimo {args.min_safra}", file=sys.stderr)
            continue

        print(f"Processando {arquivo.name} (safra {safra_label})...")
        try:
            wb = load_workbook(arquivo, data_only=True, read_only=False)
        except Exception as exc:
            print(f"[erro] não consegui abrir '{arquivo.name}': {exc}", file=sys.stderr)
            continue

        for ws in wb.worksheets:
            registros = processar_aba(ws, arquivo.name, safra_label, args.debug)
            todos_registros.extend(registros)
        wb.close()

    if not todos_registros:
        sys.exit("Nenhum registro de rendimento foi extraído. Rode com --debug para investigar.")

    df = pd.DataFrame([r.__dict__ for r in todos_registros])
    df = df.sort_values(["safra", "fazenda", "cultura"]).reset_index(drop=True)
    df.to_csv(args.output, index=False, encoding="utf-8-sig")
    print(f"\n{len(df)} registros salvos em {args.output}")

    culturas_unicas = sorted(df["cultura"].unique())
    pd.DataFrame({"cultura": culturas_unicas}).to_csv(args.culturas_output, index=False, encoding="utf-8-sig")
    print(f"{len(culturas_unicas)} culturas únicas salvas em {args.culturas_output}:")
    for c in culturas_unicas:
        print(f"  - {c}")


if __name__ == "__main__":
    main()
