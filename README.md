# Conciliação de Contas a Receber

Projeto para conciliar registros de contas a receber em planilhas Excel existentes. O script adiciona uma coluna `STATUS` com o resultado das regras de conciliação e formata a célula.

## Requisitos

- Python 3.10+
- Dependências em `requeriments.txt`: pandas, openpyxl, etc.

## Uso

```bash
python "contas a receber.py" "arquivo.xlsx" [--aba "NomeDaAba"] [--sobrescrever]
```

Exemplo:

```bash
python "contas a receber.py" "dados.xlsx" --aba "Base" --sobrescrever
```

## Regras de conciliação

- Agrupa por `Luc`, `Comp`.
- Usa coluna `Mov` para definir:
  - se todos positivos: `em aberto`
  - se todos negativos: `não encontrado`
  - se soma zero: `conciliado`
  - se soma diferente de zero: `parcial`

## Arquivos do projeto

- `contas a receber.py` — script principal.
- `config.py` — configurações de status e colunas.
- `utils.py` — funções utilitárias de leitura/escrita.
- `pyproject.toml` — metadados do projeto.
- `requeriments.txt` — lista de dependências para instalar.
- `.gitignore` — arquivos/pastas ignorados no Git.

## Instalação

1. Crie e ative um ambiente virtual (recomendado):

```bash
python -m venv venv
venv\Scripts\activate
```

2. Instale dependências:

```bash
python -m pip install -r requeriments.txt
```

## Execução

```bash
python "contas a receber.py" "caminho/arquivo.xlsx" [--aba "NomeDaAba"] [--sobrescrever]
```

### Exemplo

```bash
python "contas a receber.py" "teste/dados_teste.xlsx"
```

