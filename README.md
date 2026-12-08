# tomate_printing

Gera as etiquetas de expedição de uma fábrica de autopeças e fixadores (CIMEPARTS): uma etiqueta por **caixa** e uma por **palete**, em PDF no tamanho 150 × 100 mm.

## Por que

Na expedição, cada pedido sai em várias caixas, e cada caixa precisa de uma etiqueta com cliente, produto, pedido, "caixa 2 de 5" e quantidade. Fazer isso à mão a partir do PDF do pedido exige contas para cada item: quantas caixas um pedido de 1.250 peças ocupa? Quanto vai na última?

Estes scripts leem o PDF que o ERP já gera, dividem cada item em caixas conforme a capacidade cadastrada para o produto e emitem o PDF das etiquetas.

## Como funciona

```
PDF do pedido/romaneio (ERP)
        │
        ▼
order_to_boxes.py ──► Etiquetas Pedido <nº> Data <data>.xlsx   (uma linha por caixa)
        ▲                       │
BASE/base_quantities.xlsx       │   (dá para conferir e corrigir no Excel)
(peças por caixa)               ▼
                         box_labels.py ──► etiquetas_pedido_<nº>_<data>.pdf

Imprimir Etiqueta de Pallet.xlsx ──► pallet_labels.py ──► Pallet_<data>.pdf
```

1. **`order_to_boxes.py`**: lê o primeiro PDF da pasta com `pdfplumber` e reconhece, com expressões regulares, os dois layouts do ERP: romaneio e pedido. Extrai cliente, número do pedido e os itens (código, descrição, quantidade). Para cada item, busca em `BASE/base_quantities.xlsx` quantas peças cabem numa caixa e calcula as caixas cheias e o resto. Produto sem capacidade cadastrada usa 10 por caixa, com aviso na tela. O resultado sai numa planilha, para a expedição conferir antes de imprimir.
2. **`box_labels.py`**: lê a planilha `Etiquetas Pedido*.xlsx`, valida as colunas e gera um PDF com uma página por caixa (`reportlab`). Textos longos, como a descrição, quebram em até 3 linhas.
3. **`pallet_labels.py`**: gera a etiqueta do palete (cliente, endereço, NF e transportadora) a partir de `Imprimir Etiqueta de Pallet.xlsx`. Se a planilha não existe, cria um modelo em branco com as colunas certas.

Os erros aparecem em português, numa janela que espera o Enter, porque na fábrica os scripts rodam como executável, com dois cliques. Os detalhes vão para o `labels.log`.

## Uso

```powershell
pip install -r requirements.txt

python order_to_boxes.py    # com o PDF do pedido e a pasta BASE/ ao lado do script
python box_labels.py        # na pasta da planilha Etiquetas Pedido*.xlsx
python pallet_labels.py     # na pasta da planilha Imprimir Etiqueta de Pallet.xlsx
```

Planilhas de entrada:

| Arquivo | Colunas |
|---|---|
| `BASE/base_quantities.xlsx` | `Produto`, `Qtd.Embalagem` |
| `Imprimir Etiqueta de Pallet.xlsx` | `Cliente`, `Rua`, `Bairro`, `Cidade`, `NF`, `Transportadora` |

Na fábrica, cada script é distribuído como executável feito com PyInstaller (`pyinstaller --onefile order_to_boxes.py`). O `order_to_boxes.py` procura o PDF e a pasta `BASE/` ao lado do `.exe`.

## Tecnologias

Python · pdfplumber · pandas · openpyxl · reportlab · PyInstaller
