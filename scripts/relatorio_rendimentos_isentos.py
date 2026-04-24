"""
relatorio_rendimentos_isentos.py
=================================
Extrai dados de Rendimentos Isentos (EFD-Reinf) do banco Domínio via ODBC
e gera relatório Excel formatado.

Caminho na plataforma:
  Módulo Fiscal > Relatórios > Informativos > Federais >
  EDF-REINF > Enviar Arquivos > Outros Dados > Rendimentos Isentos

Colunas do relatório:
  Código | Razão Social | Data de Emissão | Beneficiário | Nat. Rend. | Valor

Uso:
  python relatorio_rendimentos_isentos.py
  python relatorio_rendimentos_isentos.py --competencia 2026-02-01
  python relatorio_rendimentos_isentos.py --output C:\\Relatorios
"""

import os
import sys
import argparse
import logging
from pathlib import Path
from datetime import datetime, date

import pyodbc
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuração de logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constantes de estilo Excel
# ---------------------------------------------------------------------------
COR_CABECALHO_BG  = "1F3864"   # Azul escuro
COR_CABECALHO_FG  = "FFFFFF"   # Branco
COR_LINHA_PAR     = "E8EFF7"   # Azul claro alternado
COR_LINHA_IMPAR   = "FFFFFF"   # Branco
COR_BORDA         = "B8CCE4"   # Azul-cinza para bordas

COLUNAS = [
    ("Código",          12),
    ("Razão Social",    45),
    ("Data de Emissão", 16),
    ("Beneficiário",    20),
    ("Nat. Rend.",       55),
    ("Valor",           15),
]


# ---------------------------------------------------------------------------
# Conexão ODBC
# ---------------------------------------------------------------------------
def conectar_dominio() -> pyodbc.Connection:
    """Conecta ao banco Domínio via ODBC usando variáveis de ambiente."""
    dsn = os.environ.get("DB_DSN", "Contabil")
    uid = os.environ.get("DB_USER", "")
    pwd = os.environ.get("DB_PASSWORD", "")

    if not uid or not pwd:
        raise ValueError(
            "Credenciais faltando. Configure DB_USER e DB_PASSWORD no arquivo .env"
        )

    conn_str = f"DSN={dsn};UID={uid};PWD={pwd}"
    log.info("Conectando ao banco Domínio (DSN=%s, usuário=%s)...", dsn, uid)

    conn = pyodbc.connect(conn_str, timeout=30)

    # Encoding — Domínio usa Latin-1 internamente
    conn.setdecoding(pyodbc.SQL_CHAR,  encoding="latin-1")
    conn.setdecoding(pyodbc.SQL_WCHAR, encoding="utf-8")

    log.info("Conexão estabelecida com sucesso.")
    return conn


# ---------------------------------------------------------------------------
# Extração de dados
# ---------------------------------------------------------------------------
QUERY_RENDIMENTOS_ISENTOS = """
SELECT
    e.codi_emp                      AS Codigo,
    e.nome_emp                      AS Razao_Social,
    r.DATA_RENDIMENTO               AS Data_Emissao,
    r.BENEFICIARIO                  AS Beneficiario,
    COALESCE(n.DESCRICAO, CAST(r.CODI_NAT_RENDIMENTO AS VARCHAR(20)))
                                    AS Nat_Rend,
    r.VALOR                         AS Valor
FROM bethadba.EFOUTROSDADOS_REINF_RENDIMENTOS_ISENTOS r
JOIN bethadba.geempre e
    ON e.codi_emp = r.CODI_EMP
LEFT JOIN bethadba.EFNATUREZA_RENDIMENTOS_ISENTOS n
    ON n.CODI_NAT_RENDIMENTO = r.CODI_NAT_RENDIMENTO
WHERE r.COMPETENCIA = ?
  {filtro_cliente}
ORDER BY e.codi_emp ASC, r.DATA_RENDIMENTO ASC, r.I_RENDIMENTO_ISENTO ASC
"""


def extrair_dados(conn: pyodbc.Connection, competencia: str, codi_emp: int = None) -> list[dict]:
    """
    Executa a query e retorna lista de dicionários com os dados.

    Args:
        conn:        Conexão ODBC ativa
        competencia: Data no formato 'YYYY-MM-DD' (ex: '2026-03-01')
        codi_emp:    Opcional - Código da empresa para filtrar
    """
    filtro_cliente = ""
    params = [competencia]

    if codi_emp:
        log.info("Filtrando extração para o cliente: %d", codi_emp)
        filtro_cliente = "AND e.codi_emp = ?"
        params.append(codi_emp)

    query = QUERY_RENDIMENTOS_ISENTOS.format(filtro_cliente=filtro_cliente)

    log.info("Extraindo dados para competência %s...", competencia)

    cursor = conn.cursor()
    cursor.execute(query, params)

    colunas = [desc[0] for desc in cursor.description]
    linhas  = []

    for row in cursor.fetchall():
        registro = {}
        for col, val in zip(colunas, row):
            # Tratar None → valor padrão adequado
            if val is None:
                if col == "Valor":
                    val = 0.0
                else:
                    val = ""
            # Limpar strings (remover espaços extras)
            if isinstance(val, str):
                val = val.strip()
            registro[col] = val
        linhas.append(registro)

    log.info("Total de registros encontrados: %d", len(linhas))

    if not linhas:
        log.warning(
            "Nenhum registro encontrado para competência %s.", competencia
        )

    return linhas


# ---------------------------------------------------------------------------
# Geração do Excel
# ---------------------------------------------------------------------------
def _borda_fina(cor: str = COR_BORDA) -> Border:
    lado = Side(style="thin", color=cor)
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def gerar_excel(dados: list[dict], competencia: str, caminho_saida: Path) -> Path:
    """
    Cria o arquivo Excel formatado com os dados extraídos.

    Args:
        dados:        Lista de registros (dicts)
        competencia:  String 'YYYY-MM-DD' usada no filtro
        caminho_saida: Diretório onde o arquivo será salvo

    Returns:
        Path completo do arquivo gerado
    """
    # Derivar mês/ano para o título e nome do arquivo
    dt_comp  = date.fromisoformat(competencia)
    mes_ano  = dt_comp.strftime("%m/%Y")      # 03/2026
    sufixo   = dt_comp.strftime("%m%Y")       # 032026
    nome_arq = f"rendimentos_isentos_{sufixo}.xlsx"
    arquivo  = caminho_saida / nome_arq

    wb = Workbook()
    ws = wb.active
    ws.title = f"Rend Isentos {dt_comp.strftime('%m-%Y')}"

    # -------------------------------------------------------------------
    # Linha 1: Título
    # -------------------------------------------------------------------
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUNAS))
    celula_titulo = ws.cell(row=1, column=1)
    celula_titulo.value     = f"EFD-Reinf — Rendimentos Isentos — Competência {mes_ano}"
    celula_titulo.font      = Font(name="Calibri", bold=True, size=13, color=COR_CABECALHO_FG)
    celula_titulo.fill      = PatternFill("solid", fgColor=COR_CABECALHO_BG)
    celula_titulo.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # -------------------------------------------------------------------
    # Linha 2: Subtítulo / geração
    # -------------------------------------------------------------------
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(COLUNAS))
    celula_sub = ws.cell(row=2, column=1)
    celula_sub.value     = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}   |   Registros: {len(dados)}"
    celula_sub.font      = Font(name="Calibri", italic=True, size=10, color="555555")
    celula_sub.fill      = PatternFill("solid", fgColor="D6E4F0")
    celula_sub.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # -------------------------------------------------------------------
    # Linha 3: Cabeçalhos
    # -------------------------------------------------------------------
    LINHA_CAB = 3
    for col_idx, (titulo, largura) in enumerate(COLUNAS, start=1):
        cel = ws.cell(row=LINHA_CAB, column=col_idx)
        cel.value     = titulo
        cel.font      = Font(name="Calibri", bold=True, size=11, color=COR_CABECALHO_FG)
        cel.fill      = PatternFill("solid", fgColor=COR_CABECALHO_BG)
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cel.border    = _borda_fina()
        ws.column_dimensions[get_column_letter(col_idx)].width = largura

    ws.row_dimensions[LINHA_CAB].height = 22

    # -------------------------------------------------------------------
    # Linhas de dados
    # -------------------------------------------------------------------
    LINHA_INICIO = 4
    fmt_data  = "DD/MM/YYYY"
    fmt_moeda = '#,##0.00'       # 1.234,56 (o Excel aplica sep. milhar do locale)

    for i, reg in enumerate(dados):
        linha = LINHA_INICIO + i
        cor_bg = COR_LINHA_PAR if i % 2 == 0 else COR_LINHA_IMPAR
        fill   = PatternFill("solid", fgColor=cor_bg)
        fonte  = Font(name="Calibri", size=10)
        borda  = _borda_fina()

        valores = [
            reg.get("Codigo",       ""),
            reg.get("Razao_Social", ""),
            reg.get("Data_Emissao", ""),
            reg.get("Beneficiario", ""),
            reg.get("Nat_Rend",     ""),
            reg.get("Valor",        0.0),
        ]

        alinhamentos = [
            Alignment(horizontal="center"),   # Código
            Alignment(horizontal="left"),     # Razão Social
            Alignment(horizontal="center"),   # Data
            Alignment(horizontal="center"),   # Beneficiário
            Alignment(horizontal="left",  wrap_text=True),  # Nat. Rend.
            Alignment(horizontal="right"),    # Valor
        ]

        for col_idx, (valor, alinhamento) in enumerate(zip(valores, alinhamentos), start=1):
            cel = ws.cell(row=linha, column=col_idx, value=valor)
            cel.font      = fonte
            cel.fill      = fill
            cel.border    = borda
            cel.alignment = alinhamento

            # Formatar data
            if col_idx == 3 and isinstance(valor, (date, datetime)):
                cel.number_format = fmt_data

            # Formatar valor monetário
            if col_idx == 6:
                cel.number_format = fmt_moeda

    # -------------------------------------------------------------------
    # Congelar painel no cabeçalho
    # -------------------------------------------------------------------
    ws.freeze_panes = ws.cell(row=LINHA_INICIO, column=1)

    # -------------------------------------------------------------------
    # Filtro automático
    # -------------------------------------------------------------------
    ws.auto_filter.ref = (
        f"A{LINHA_CAB}:{get_column_letter(len(COLUNAS))}{LINHA_CAB + len(dados)}"
    )

    # -------------------------------------------------------------------
    # Salvar
    # -------------------------------------------------------------------
    caminho_saida.mkdir(parents=True, exist_ok=True)
    wb.save(arquivo)
    log.info("Arquivo Excel salvo em: %s", arquivo)

    return arquivo


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extrai Rendimentos Isentos (EFD-Reinf) do banco Domínio e gera Excel."
    )
    parser.add_argument(
        "--competencia",
        metavar="YYYY-MM-DD",
        help="Competência a extrair (ex: 2026-03-01). Padrão: variável COMPETENCIA_PADRAO no .env",
    )
    parser.add_argument(
        "--cliente",
        type=int,
        help="Código da empresa específico para extração (ex: 528).",
    )
    parser.add_argument(
        "--output",
        metavar="CAMINHO",
        help="Pasta de saída para o Excel. Padrão: ./output",
    )
    return parser.parse_args()


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    # Carregar .env do diretório do script ou do diretório de trabalho
    script_dir = Path(__file__).parent.parent
    dotenv_path = script_dir / ".env"
    if dotenv_path.exists():
        load_dotenv(dotenv_path)
        log.info("Variáveis carregadas de: %s", dotenv_path)
    else:
        load_dotenv()
        log.warning(
            "Arquivo .env não encontrado em %s. Usando variáveis do ambiente.", dotenv_path
        )

    args = parse_args()

    # Determinar competência
    competencia = (
        args.competencia
        or os.environ.get("COMPETENCIA_PADRAO", "2026-03-01")
    )

    # Validar formato da competência
    try:
        dt_comp = date.fromisoformat(competencia)
        if dt_comp.day != 1:
            log.warning(
                "Competência '%s' não começa no dia 01. Ajustando para %s.",
                competencia,
                dt_comp.replace(day=1).isoformat(),
            )
            competencia = dt_comp.replace(day=1).isoformat()
    except ValueError:
        log.error("Formato de competência inválido: '%s'. Use YYYY-MM-DD.", competencia)
        sys.exit(1)

    # Determinar pasta de saída
    output_dir = Path(
        args.output or os.environ.get("OUTPUT_DIR", "./output")
    )

    log.info("=" * 60)
    log.info("EFD-Reinf — Rendimentos Isentos")
    log.info("Competência : %s (%s)", competencia, date.fromisoformat(competencia).strftime("%m/%Y"))
    log.info("Saída       : %s", output_dir.resolve())
    log.info("=" * 60)

    # Conectar e extrair
    try:
        conn  = conectar_dominio()
        dados = extrair_dados(conn, competencia, codi_emp=args.cliente)
        conn.close()
    except pyodbc.Error as exc:
        log.error("Erro ODBC: %s", exc)
        sys.exit(1)
    except ValueError as exc:
        log.error("%s", exc)
        sys.exit(1)

    if not dados:
        log.warning("Nenhum dado encontrado. Nenhum arquivo Excel será gerado.")
        sys.exit(0)

    # Gerar Excel
    try:
        arquivo = gerar_excel(dados, competencia, output_dir)
        print(f"\nRelatório gerado com sucesso: {arquivo}")
    except Exception as exc:
        log.error("Erro ao gerar Excel: %s", exc)
        sys.exit(1)


if __name__ == "__main__":
    main()
