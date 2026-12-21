# Inventário turístico — turismo.douroetamega.pt

- `crawler/crawl.py` — percorre todas as páginas internas (incluindo a paginação oculta das listagens, 12 itens/página).
- `crawler/parse.py` — extrai cada ficha, descarrega fotografias (resolução original) e KML, e gera o Excel.
- `output/douroetamega_turismo.xlsx` — resultado (folhas: Resumo, Pontos de Interesse, Fotografias, Páginas do site, Secções, Erros e exclusões).
- `output/kml/` — ficheiros GPS de cada ficha/percurso.

```bash
pip install requests beautifulsoup4 lxml openpyxl pillow
python3 crawler/crawl.py raw
python3 crawler/parse.py raw output
```

As fotografias (`output/fotografias/`, ~584 MB) não estão no repositório; o script descarrega-as de novo.
