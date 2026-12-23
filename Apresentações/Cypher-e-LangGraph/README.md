# Apresentações: Neo4j Cypher e LangGraph

- `apresentacao_cypher.pdf` — Neo4j / Cypher (44 slides)
- `apresentacao_langgraph.pdf` — LangGraph na prática (52 slides)

Os PDFs são gerados pelos scripts Python (que também geram os `.pptx`):

```bash
uv run --with python-pptx python gerar_apresentacao_completa.py   # Cypher
uv run --with python-pptx python gerar_apresentacao_langgraph.py  # LangGraph
```

`exportar_pdf.py` converte os slides em HTML/SVG e imprime o PDF com o Google Chrome headless (macOS).
