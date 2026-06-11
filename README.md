# Painel BI Caedu

Dashboard local em Python para acompanhamento de chamados GLPI, com filtros por dia, mes, ano, tipo de ticket e grupo solucionador. O botao **Criar book mensal** gera um arquivo PowerPoint editavel com os principais indicadores do periodo filtrado.

## Como executar

```powershell
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Depois, abra:

```text
http://127.0.0.1:5000
```

## Planilha

O app tenta carregar automaticamente:

```text
C:\Users\User\Downloads\glpi0906.xlsx
```

Tambem e possivel enviar outro XLSX pelo campo **Atualizar planilha** no rodape do dashboard.

## Book mensal

O PowerPoint e gerado em `output/` e baixado automaticamente pelo navegador. Ele usa graficos e caixas de texto editaveis, nao apenas imagens.

## Colunas reconhecidas

O leitor foi feito para aceitar variacoes comuns de exportacao GLPI, como:

- `Status`, `Situacao` ou `Estado`
- `Data de abertura`, `Criado em` ou `Creation date`
- `Data de fechamento`, `Solucionado em` ou `Resolvedate`
- `Prioridade`, `Urgencia` ou `Criticidade`
- `Tipo`, `Tipo Ticket` ou `Tipo de chamado`
- `Grupo Solucionador`, `Grupo Tecnico` ou `Grupo`
- `Tecnico`, `Analista`, `Responsavel` ou `Atribuido a`
- `Solicitante`, `Requerente` ou `Requester`
- `Localidade`, `Localizacao`, `Loja` ou `Unidade`
- `Categoria`, `Titulo`, `Assunto`, `Descricao` ou `Ofensor`
