# Extração PNCP — almoxarifado virtual

Script em Python que consulta a API pública do [PNCP](https://www.gov.br/pncp/pt-br) e gera um Excel com pregões (e modalidades configuradas) cujo objeto contém termos definidos no código, incluindo itens, vencedores e valores.

## Uso

```bash
pip install -r requirements.txt
python extrair_pncp.py
```

Parâmetros (intervalo de dias, termos, modalidades, nome do arquivo de saída, pausa entre requisições) estão no topo de `extrair_pncp.py`.

## Dependências

- `requests`, `pandas`, `openpyxl`, `tqdm`

## Publicar no GitHub

1. Instale o [Git](https://git-scm.com/download/win) e reinicie o terminal.
2. No GitHub: **New repository** (pode deixar sem README se já existir nesta pasta).
3. No PowerShell, na pasta do projeto:

```powershell
cd "c:\Users\pedro\OneDrive\Documentos\API PAULO"
git init
git add extrair_pncp.py requirements.txt README.md .gitignore
git commit -m "Add script de extração PNCP para Excel"
git branch -M main
git remote add origin https://github.com/ne0ngh0st/API-PNCP.git
git push -u origin main
```

Na primeira vez, o Git pode pedir login (token pessoal ou GitHub Desktop).

Arquivos gerados (`.xlsx`) e `__pycache__` estão no `.gitignore` e não sobem para o repositório.
