# EFD-Reinf — Extração de Rendimentos Isentos

> Automação Python para extração de dados fiscais do sistema **Domínio Sistemas**,
> gerando relatórios Excel formatados diretamente da base de dados via ODBC.

![Python](https://img.shields.io/badge/Python-3.9%2B-blue?logo=python)
![License](https://img.shields.io/badge/License-MIT-green)
![ODBC](https://img.shields.io/badge/Driver-SQL%20Anywhere%20(32--bit)-orange)

---

## O Problema

Contadores que utilizam o sistema **Domínio Sistemas** precisam gerar mensalmente o
relatório de **Rendimentos Isentos** (EFD-Reinf) para todos os clientes da carteira.
O processo manual exige navegar por: `Módulo Fiscal → Relatórios → Informativos →
Federais → EFD-Reinf → Enviar Arquivos → Outros Dados → Rendimentos Isentos`,
**repetindo a operação cliente a cliente** — o que, em escritórios com centenas de
empresas, consome horas de trabalho improdutivo a cada competência.

Além disso, a plataforma não oferece exportação consolidada: cada cliente é gerado
individualmente, sem visão agregada para análise ou entrega ao responsável.

---

## A Solução

Este projeto **automatiza 100% da extração** ao acessar diretamente o banco de dados
Sybase SQL Anywhere da Domínio via **ODBC**, consolidando os dados de todos os clientes
em um único arquivo Excel formatado — em segundos.

### Por que acesso direto ao banco?

| Alternativa | Problema |
|-------------|----------|
| Automação de interface (RPA/click) | Frágil, lenta, quebra com atualizações da plataforma |
| API oficial da Domínio | Não expõe dados de escrituração fiscal neste nível de detalhe |
| Exportação manual pela UI | Processo inviável para múltiplos clientes, sem consolidação |
| **Acesso ODBC direto ao banco** | ✅ Rápido, confiável, independente de UI, 100% automatizável |

O banco de dados do Domínio é um **Sybase SQL Anywhere**, acessível via DSN ODBC
configurável no Windows. A query une três tabelas do schema `bethadba`:

```sql
SELECT
    e.codi_emp      AS Codigo,
    e.nome_emp      AS Razao_Social,
    r.DATA_RENDIMENTO AS Data_Emissao,
    r.BENEFICIARIO  AS Beneficiario,
    n.DESCRICAO     AS Nat_Rend,
    r.VALOR         AS Valor
FROM bethadba.EFOUTROSDADOS_REINF_RENDIMENTOS_ISENTOS r
JOIN bethadba.geempre e ON e.codi_emp = r.CODI_EMP
LEFT JOIN bethadba.EFNATUREZA_RENDIMENTOS_ISENTOS n
    ON n.CODI_NAT_RENDIMENTO = r.CODI_NAT_RENDIMENTO
WHERE r.COMPETENCIA = '2026-03-01'
ORDER BY e.codi_emp, r.DATA_RENDIMENTO
```

---

## Stack Técnico

| Componente | Tecnologia | Motivo da Escolha |
|------------|------------|-------------------|
| Linguagem | Python 3.x | Produtividade, ecossistema de dados |
| Conexão DB | `pyodbc` (32-bit) | Compatibilidade com driver SQL Anywhere 32-bit |
| Excel | `openpyxl` | Controle total sobre formatação sem dependência do Excel instalado |
| Configuração | `python-dotenv` | Separação entre código e credenciais |
| Driver ODBC | SQL Anywhere (Sybase) | Exigência do banco Domínio |

> ⚠️ **Importante:** O driver SQL Anywhere da Domínio é **32-bit**. O Python
> utilizado deve obrigatoriamente ser **32-bit** (`Python3xx-32`) para evitar
> incompatibilidade de arquitetura ODBC (`IM014`).

---

## Pré-requisitos

- **Python 3.9+ (32-bit)** — compatível com o driver ODBC da Domínio
- **Driver SQL Anywhere** instalado (incluso na instalação do Domínio Sistemas)
- **DSN ODBC** chamado `Contabil` configurado no Gerenciador ODBC 32-bit do Windows
  (`C:\Windows\SysWOW64\odbcad32.exe`)
- Credenciais de acesso ao banco Domínio

---

## Instalação

```powershell
# 1. Clonar o repositório
git clone https://github.com/cors4rio/efd_reinf_contabil.git
cd efd_reinf_contabil

# 2. Instalar dependências (use o Python 32-bit)
& "C:\caminho\para\python32\python.exe" -m pip install -r requirements.txt

# 3. Configurar credenciais
copy .env.example .env
# Editar .env com DB_USER e DB_PASSWORD do seu ambiente Domínio
```

---

## Configuração (`.env`)

```env
DB_DSN=Contabil               # Nome do DSN ODBC configurado no Windows
DB_USER=seu_usuario           # Usuário do banco Domínio
DB_PASSWORD=sua_senha         # Senha do banco Domínio
COMPETENCIA_PADRAO=2026-03-01 # Competência padrão (YYYY-MM-DD, sempre dia 01)
OUTPUT_DIR=./output           # Pasta de saída dos relatórios
```

---

## Uso

```powershell
# Extrair todos os clientes (competência padrão do .env)
& "C:\...\python32\python.exe" scripts/relatorio_rendimentos_isentos.py

# Especificar competência manualmente
& "C:\...\python32\python.exe" scripts/relatorio_rendimentos_isentos.py --competencia 2026-02-01

# Testar com um único cliente (ex: código 528)
& "C:\...\python32\python.exe" scripts/relatorio_rendimentos_isentos.py --cliente 528

# Especificar pasta de saída
& "C:\...\python32\python.exe" scripts/relatorio_rendimentos_isentos.py --output C:\\Relatorios
```

---

## Saída

Arquivo Excel gerado em `./output/rendimentos_isentos_MMAAAA.xlsx`:

| Código | Razão Social | Data de Emissão | Beneficiário | Nat. Rend. | Valor |
|--------|-------------|-----------------|-------------|-----------|-------|
| 528 | EMPRESA EXEMPLO LTDA | 15/03/2026 | 12345678901 | Lucro e dividendo | 5.000,00 |
| 528 | EMPRESA EXEMPLO LTDA | 28/03/2026 | 12345678901 | Lucro e dividendo | 3.200,00 |
| 601 | OUTRA EMPRESA S/A | 10/03/2026 | 98765432100 | Bolsa ao médico residente | 1.800,00 |

**Funcionalidades do Excel gerado:**
- Cabeçalho estilizado com identidade visual
- Linhas alternadas para facilitar leitura
- Formatação automática de datas (`DD/MM/YYYY`) e valores (`#,##0.00`)
- Filtros automáticos em todas as colunas
- Painel congelado no cabeçalho para rolagem fácil

---

## Estrutura do Projeto

```
efd_reinf_contabil/
├── scripts/
│   └── relatorio_rendimentos_isentos.py  # Script principal de extração
├── .env.example                           # Modelo de variáveis de ambiente
├── .gitignore                             # Protege .env e outputs gerados
├── requirements.txt                       # Dependências Python
└── README.md                              # Este arquivo
```

---

## Segurança

- Credenciais gerenciadas via `.env` (nunca versionadas)
- Arquivo `.env` incluído no `.gitignore`
- Outputs Excel (com dados reais) excluídos do repositório
- Acesso ao banco é **somente leitura** (queries `SELECT`)

---

## Licença

MIT — livre para uso e adaptação.
