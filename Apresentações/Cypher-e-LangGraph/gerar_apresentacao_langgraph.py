#!/usr/bin/env python3
"""Apresentação detalhada sobre LangGraph (52 slides). Reaproveita helpers do deck de Cypher."""
import os
import exportar_pdf
import gerar_apresentacao_cypher as g
import gerar_apresentacao_completa as c
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "apresentacao_langgraph.pptx")
OUTPUT_PDF = os.path.join(os.path.dirname(os.path.abspath(__file__)), "apresentacao_langgraph.pdf")
CY, BL, PU, EM, AM, RO = g.C_CYAN, g.C_BLUE, g.C_PURPLE, g.C_EMERALD, g.C_AMBER, g.C_ROSE
PY = "python"


def txt(s, x, y, w, h, text, size, color, bold=False, mono=False):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.text_frame.word_wrap = True
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = text
    r.font.name = g.FONT_MONO if mono else g.FONT_SANS
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color


def dark_slide(prs):
    s = c.new_slide(prs, g.C_BG_DARK)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.14), g.SLIDE_H)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CY
    bar.line.fill.background()
    return s


def cover(prs):
    s = dark_slide(prs)
    txt(s, 0.8, 1.3, 6.5, 0.4, "GUIA PRÁTICO · PYTHON · LANGCHAIN AI", 12, CY, True)
    txt(s, 0.8, 1.9, 6.6, 1.8, "LangGraph", 60, g.C_TEXT_LIGHT, True)
    txt(s, 0.8, 3.2, 6.6, 1.4, "Construindo agentes e workflows de IA com estado, ciclos, memória e humano no loop", 20, g.C_TEXT_SUB)
    txt(s, 0.8, 5.2, 6.6, 0.4, "52 slides · +45 exemplos de código · do Hello World à produção", 13, AM, True)
    c.code_box(s, 7.7, 1.5, 5.0, 4.4, "agente.py", (
        "from langgraph.graph import (\n    StateGraph, START, END)\n\n"
        "g = StateGraph(State)\n"
        "g.add_node(\"llm\", call_llm)\n"
        "g.add_node(\"tools\", run_tools)\n"
        "g.add_edge(START, \"llm\")\n"
        "g.add_conditional_edges(\n    \"llm\", route)\n"
        "g.add_edge(\"tools\", \"llm\")\n\n"
        "app = g.compile()"), PY, maxf=13)


def closing(prs):
    s = dark_slide(prs)
    txt(s, 0.9, 1.2, 7, 1.2, "Obrigado!", 54, g.C_TEXT_LIGHT, True)
    txt(s, 0.9, 2.5, 7, 0.6, "State + Nodes + Edges = Agente", 20, CY, True, True)
    c.code_box(s, 0.9, 3.5, 6.6, 2.6, "proximo_passo.py", (
        "# 1. pip install -U langgraph langchain\n"
        "# 2. Crie um StateGraph com 2 nós\n"
        "# 3. Adicione um checkpointer\n"
        "# 4. langgraph dev  -> abra o Studio\n"
        "# 5. Evolua: tools, HITL, subgrafos"), "plain", maxf=12.5)
    g.add_card(s, Inches(8.0), Inches(1.2), Inches(4.73), Inches(5.3), fill_color=g.C_CARD_DARK,
               border_color=None, accent_top=CY)
    txt(s, 8.3, 1.5, 4.2, 0.4, "REFERÊNCIAS", 11, CY, True)
    g.add_bullets(s, Inches(8.3), Inches(2.0), Inches(4.2), Inches(4.4), [
        ("Docs: ", "langchain-ai.github.io/langgraph"),
        ("GitHub: ", "github.com/langchain-ai/langgraph"),
        ("LangChain Academy: ", "academy.langchain.com (curso gratuito de LangGraph)"),
        ("LangSmith: ", "smith.langchain.com"),
        ("Referência de API: ", "reference.langchain.com/python"),
    ], font_size=12.5, text_color=g.C_TEXT_LIGHT, space_after=10)


def build(prs):
    cover(prs)
    skip = {1}
    mark = lambda: skip.add(len(prs.slides))

    c.cards_slide(prs, "Roteiro", "Agenda da Apresentação",
                  "Seis blocos para dominar LangGraph, sempre com código executável.", [
        ("01 · Fundamentos", "O que é, quando usar, modelo mental, instalação, primeiro grafo e anatomia da API.", CY, None),
        ("02 · Estado", "TypedDict, reducers, mensagens, Pydantic, schemas de entrada/saída, nós e Runtime.", BL, None),
        ("03 · Controle de fluxo", "Edges condicionais, Command, Send, loops, subgrafos, paralelismo e Functional API.", PU, None),
        ("04 · Agentes", "Tool calling, servidores MCP, ReAct do zero, ToolNode, prebuilt, RAG agêntico e multiagente.", EM, None),
        ("05 · Persistência e HITL", "Checkpointers, threads, time travel, interrupt, Store e streaming.", AM, None),
        ("06 · Produção", "Retry, cache, LangSmith, Studio, deploy, testes, boas práticas e exercícios.", RO, None),
    ])

    # ---------------- 1. FUNDAMENTOS
    c.section_slide(prs, 1, "Fundamentos", "Entenda o modelo mental de grafos de estado e crie seu primeiro app.",
                    ["Quando usar (e quando não)", "State, Nodes e Edges", "Instalação e ambiente", "Hello World e API do Runnable"]); mark()
    c.cards_slide(prs, "Fundamentos", "O que é o LangGraph?",
                  "Framework de orquestração de baixo nível para agentes com estado e longa duração.", [
        ("Grafos de estado", "Modele o agente como nós (funções) e arestas (transições) que compartilham um estado tipado.", CY, None),
        ("Ciclos e ramificações", "Loops reais (LLM → tool → LLM), condicionais e paralelismo — algo difícil em cadeias lineares.", BL, None),
        ("Persistência", "Checkpoints automáticos a cada passo: pausa, retomada, replay e memória de conversas.", PU, None),
        ("Humano no loop", "Interrompa a execução para aprovação ou edição e retome exatamente de onde parou.", EM, None),
        ("Streaming", "Tokens, atualizações de estado e eventos customizados em tempo real.", AM, None),
        ("Independente", "Funciona com ou sem LangChain; qualquer LLM, SDK ou função Python pode ser um nó.", RO, None),
    ])

    c.table_slide(prs, "Fundamentos", "Quando usar LangGraph (e quando não)",
                  "Escolha a abstração mais simples que resolva o problema.", [
        ["Cenário", "Melhor opção", "Motivo"],
        ["Prompt → LLM → resposta", "Chamada direta / LCEL", "Sem estado nem decisões"],
        ["Pipeline fixo e linear", "LCEL (prompt | llm | parser)", "Simples e componível"],
        ["Agente com ferramentas em loop", "LangGraph", "Ciclos controlados + estado"],
        ["Fluxo com aprovação humana", "LangGraph", "interrupt + checkpoints"],
        ["Multiagente / roteamento", "LangGraph", "Controle explícito do fluxo"],
        ["Agente padrão rápido", "create_react_agent / create_agent", "Pronto em poucas linhas"],
    ], [4.0, 3.9, 4.23], mono_cols=(1,),
        footnote=[("Regra de ouro: ", "comece simples; migre para LangGraph quando precisar de loops, estado durável ou controle fino.")])

    c.graph_slide(prs, "Fundamentos", "Modelo Mental: State, Nodes e Edges",
                  "Três conceitos explicam 90% do LangGraph.",
                  [(1.35, 3.25, 0.50, "START", "início", g.C_CARD_DARK),
                   (3.55, 3.25, 0.58, "node", "analisar", BL),
                   (3.55, 5.45, 0.58, "node", "responder", PU),
                   (5.70, 5.45, 0.50, "END", "fim", RO)],
                  [(0, 1, ""), (1, 2, "state"), (2, 3, "")],
                  ("conceitos.py",
                   "# STATE  -> dict tipado compartilhado\n"
                   "class State(TypedDict):\n    pergunta: str\n    resposta: str\n\n"
                   "# NODES  -> função(state) -> update parcial\n"
                   "def analisar(s: State):\n    return {\"pergunta\": s[\"pergunta\"].strip()}\n"
                   "def responder(s: State):\n    return {\"resposta\": \"ok\"}\n\n"
                   "# EDGES  -> ordem de execução\n"
                   "g.add_edge(START, \"analisar\")\n"
                   "g.add_edge(\"analisar\", \"responder\")\n"
                   "g.add_edge(\"responder\", END)", PY),
                  [("State: ", "a memória tipada compartilhada entre os passos."),
                   ("Node: ", "lê o estado, faz o trabalho e devolve updates."),
                   ("Edge: ", "define qual nó (ou END) executa a seguir.")],
                  "Fluxo em super-steps")

    c.code_slide(prs, "Fundamentos", "Instalação e Configuração",
                 "Pacote enxuto; integrações de LLM vêm de pacotes à parte.", [
        ("setup.sh", "# ambiente isolado\npython -m venv .venv\nsource .venv/bin/activate\n\n"
         "# núcleo\npip install -U langgraph\n\n"
         "# integrações de modelo\npip install -U langchain langchain-openai\npip install -U langchain-anthropic\n\n"
         "# checkpointers e CLI\npip install langgraph-checkpoint-sqlite\npip install langgraph-checkpoint-postgres\n"
         "pip install -U \"langgraph-cli[inmem]\"\n\n"
         "# chaves de API\nexport OPENAI_API_KEY=sk-...\nexport LANGSMITH_TRACING=true\nexport LANGSMITH_API_KEY=ls-...", "plain")],
                 [("Python 3.10+ ", "é requerido nas versões recentes."),
                  ("langgraph ", "é o núcleo; checkpointers são pacotes opcionais."),
                  ("LANGSMITH_TRACING ", "ativa tracing sem alterar código."),
                  ("Use .env ", "e python-dotenv para guardar chaves."),
                  ("Fixe versões ", "no requirements: a API evolui rápido.")], "Dicas")

    c.code_slide(prs, "Fundamentos", "Seu Primeiro Grafo: Hello LangGraph",
                 "Dois nós em sequência, sem LLM — só para entender a mecânica.", [
        ("hello.py", "from typing import TypedDict\nfrom langgraph.graph import StateGraph, START, END\n\n"
         "class State(TypedDict):\n    nome: str\n    saudacao: str\n\n"
         "def montar(state: State):\n    return {\"saudacao\": f\"Olá, {state['nome']}\"}\n\n"
         "def enfeitar(state: State):\n    return {\"saudacao\": state[\"saudacao\"] + \" !!!\"}\n\n"
         "g = StateGraph(State)\ng.add_node(\"montar\", montar)\ng.add_node(\"enfeitar\", enfeitar)\n"
         "g.add_edge(START, \"montar\")\ng.add_edge(\"montar\", \"enfeitar\")\ng.add_edge(\"enfeitar\", END)\n\n"
         "app = g.compile()\n"
         "print(app.invoke({\"nome\": \"Ana\"}))\n"
         "# {'nome': 'Ana', 'saudacao': 'Olá, Ana !!!'}", PY)],
                 [("StateGraph(State) ", "recebe o schema do estado."),
                  ("add_node ", "registra uma função com um nome."),
                  ("compile() ", "valida e devolve um app executável."),
                  ("invoke ", "roda até o END e retorna o estado final."),
                  ("Nós retornam ", "apenas o que mudou (update parcial).")])

    c.cards_slide(prs, "Fundamentos", "Anatomia da API: Do Builder ao Runnable",
                  "Todo grafo compilado é um Runnable com o mesmo contrato do LangChain.", [
        ("StateGraph", "Builder: você declara nós, arestas e schema. Ainda não é executável.", CY, "g = StateGraph(State)"),
        ("compile()", "Valida topologia, liga checkpointer/store e gera o CompiledStateGraph.", BL, "app = g.compile(\n  checkpointer=saver)"),
        ("invoke / ainvoke", "Executa até o fim e retorna o estado final (sync e async).", PU, "app.invoke(inp, config)"),
        ("stream / astream", "Emite resultados parciais conforme os nós terminam.", EM, "for ev in app.stream(inp):"),
        ("get_state", "Lê o snapshot atual de uma thread (requer checkpointer).", AM, "app.get_state(config)"),
        ("get_graph", "Exporta a topologia para Mermaid/PNG — ótimo para docs.", RO, "app.get_graph()\n .draw_mermaid()"),
    ], code_lang=PY)

    # ---------------- 2. ESTADO
    c.section_slide(prs, 2, "Estado", "Defina canais tipados, reducers, controle de contexto e contratos de entrada/saída.",
                    ["TypedDict e reducers", "add_messages e MessagesState", "trim_messages e RemoveMessage", "Pydantic, I/O schemas e nós"]); mark()
    c.code_slide(prs, "Estado", "State com TypedDict",
                 "O schema define as chaves (canais) do grafo; o padrão é sobrescrever o valor.", [
        ("state_basico.py", "from typing import TypedDict\n\n"
         "class State(TypedDict):\n    pergunta: str\n    contexto: list[str]\n    resposta: str\n    tentativas: int\n\n"
         "def buscar(state: State):\n    docs = [\"doc A\", \"doc B\"]\n    return {\"contexto\": docs}\n\n"
         "def contar(state: State):\n    n = state.get(\"tentativas\", 0)\n    return {\"tentativas\": n + 1}\n\n"
         "# Chaves não retornadas permanecem iguais.\n# Chave retornada SOBRESCREVE o valor.", PY)],
                 [("Um canal por chave ", "do schema."),
                  ("Update parcial: ", "retorne só o que muda."),
                  ("Sem reducer ", "= last-write-wins."),
                  ("Estado inicial ", "vem do input do invoke."),
                  ("TypedDict ", "é leve; Pydantic valida em runtime.")])

    c.code_slide(prs, "Estado", "Reducers: Como Combinar Atualizações",
                 "Com Annotated você define como novos valores se juntam ao anterior.", [
        ("reducers.py", "import operator\nfrom typing import Annotated, TypedDict\n\n"
         "def maior(a: int, b: int) -> int:\n    return max(a, b)\n\n"
         "class State(TypedDict):\n"
         "    logs: Annotated[list[str], operator.add]  # concatena\n"
         "    score: Annotated[int, maior]              # custom\n"
         "    ultimo: str                                # sobrescreve\n\n"
         "def a(s): return {\"logs\": [\"a rodou\"], \"score\": 3}\ndef b(s): return {\"logs\": [\"b rodou\"], \"score\": 5}\n\n"
         "# a e b em paralelo -> logs = [\"a rodou\", \"b rodou\"]\n#                        score = 5", PY)],
                 [("Reducer: ", "função (antigo, novo) → valor."),
                  ("operator.add ", "acumula listas."),
                  ("Essencial no paralelismo: ", "sem reducer, dois nós na mesma chave geram InvalidUpdateError."),
                  ("Reducers ", "também permitem acumular histórico.")])

    c.code_slide(prs, "Estado", "Mensagens: add_messages e MessagesState",
                 "O estado mais comum em agentes de chat tem uma lista de mensagens.", [
        ("mensagens.py", "from typing import Annotated, TypedDict\n"
         "from langchain_core.messages import AnyMessage, HumanMessage\n"
         "from langgraph.graph.message import add_messages\n"
         "from langgraph.graph import MessagesState\n\n"
         "class State(TypedDict):\n    messages: Annotated[list[AnyMessage], add_messages]\n\n"
         "# Atalho equivalente (e extensível):\n"
         "class Estado(MessagesState):\n    usuario_id: str\n    resumo: str\n\n"
         "app.invoke({\"messages\": [HumanMessage(\"Oi\")]})\n"
         "# também aceita tuplas: (\"user\", \"Oi\")", PY)],
                 [("add_messages ", "anexa e faz merge por ID."),
                  ("Mesmo ID ", "→ substitui a mensagem existente."),
                  ("RemoveMessage ", "apaga mensagens do histórico."),
                  ("Aceita ", "dicts, tuplas e objetos de mensagem."),
                  ("MessagesState ", "poupa boilerplate.")])

    c.code_slide(prs, "Estado", "Controle de Contexto: trim_messages e RemoveMessage",
                 "Evite estourar a janela de tokens ou inflar custos em conversas longas.", [
        ("contexto.py", "from langchain_core.messages import trim_messages, RemoveMessage\n\n"
         "# 1) Filtrar na chamada do LLM (sem apagar do checkpoint)\n"
         "def chamar_llm(state: MessagesState):\n"
         "    janela = trim_messages(\n"
         "        state[\"messages\"],\n"
         "        max_tokens=4000,\n"
         "        token_counter=len,          # ou contagem real do modelo\n"
         "        strategy=\"last\",\n"
         "        include_system=True,\n"
         "    )\n"
         "    return {\"messages\": [llm.invoke(janela)]}\n\n"
         "# 2) Apagar mensagens antigas do estado após sumarizar\n"
         "def podar(state: MessagesState):\n"
         "    antigas = [RemoveMessage(id=m.id) for m in state[\"messages\"][:-6]]\n"
         "    return {\"messages\": antigas}", PY)],
                 [("trim_messages ", "reduz apenas o que vai para o LLM."),
                  ("RemoveMessage(id=...) ", "remove do estado persistido no checkpointer."),
                  ("Padrão comum: ", "sumarizar mensagens antigas e manter as N últimas."),
                  ("include_system=True ", "preserva o prompt de sistema.")])

    c.code_slide(prs, "Estado", "Schemas: Pydantic, Input/Output e Estado Privado",
                 "Valide dados e exponha apenas o que o chamador precisa.", [
        ("pydantic_state.py", "from pydantic import BaseModel\n\n"
         "class Estado(BaseModel):\n    texto: str\n    nota: int = 0\n\n"
         "g = StateGraph(Estado)\n"
         "# valida tipos a cada entrada de nó", PY),
        ("io_schemas.py", "class Entrada(TypedDict):\n    pergunta: str\nclass Saida(TypedDict):\n    resposta: str\n"
         "class Interno(Entrada, Saida):\n    rascunho: str\n    passos: int\n\n"
         "g = StateGraph(\n    Interno,\n    input_schema=Entrada,\n    output_schema=Saida)\n"
         "# o chamador só vê pergunta -> resposta", PY)],
                 [("Pydantic: ", "validação em runtime (apenas no input do grafo e nós)."),
                  ("input_schema / output_schema: ", "restringem a API pública; o estado interno fica livre."),
                  ("Nós podem declarar ", "um schema próprio como tipo do parâmetro (estado privado entre nós).")])

    c.code_slide(prs, "Estado", "Nós em Detalhe: Config, Runtime e Async",
                 "Receba estado, configuração de execução ou contexto tipado com Runtime[Context].", [
        ("nos_config_async.py", "from langchain_core.runnables import RunnableConfig\n\n"
         "# 1) estado + config da execução\ndef n1(state: State, config: RunnableConfig):\n"
         "    user = config[\"configurable\"][\"user_id\"]\n    return {\"dono\": user}\n\n"
         "# 2) nó assíncrono (I/O concorrente)\nasync def n2(state: State):\n"
         "    r = await llm.ainvoke(state[\"messages\"])\n    return {\"messages\": [r]}", PY),
        ("runtime_context.py", "from dataclasses import dataclass\nfrom langgraph.runtime import Runtime\n\n"
         "@dataclass\nclass Context:\n    user_id: str\n    db_uri: str\n\n"
         "def buscar(state: State, runtime: Runtime[Context]):\n"
         "    return {\"dono\": runtime.context.user_id}\n\n"
         "g = StateGraph(State, context_schema=Context)\napp = g.compile()\n"
         "app.invoke(inp, context=Context(user_id=\"u1\", db_uri=\"...\"))", PY)],
                 [("RunnableConfig ", "carrega thread_id, tags e metadados da run."),
                  ("Runtime[Context] ", "(API moderna): injeta dependências e contexto tipado sem poluir o State."),
                  ("Nós async ", "permitem I/O concorrente com ainvoke / astream; retorne dict, Command ou None.")])

    # ---------------- 3. CONTROLE DE FLUXO
    c.section_slide(prs, 3, "Controle de Fluxo", "Modele desvios dinâmicos, ciclos controlados, subgrafos e paralelismo.",
                    ["Edges condicionais e Command", "Send (Map-Reduce dinâmico)", "Ciclos e recursion_limit", "Subgrafos, fan-out/fan-in e Functional API"]); mark()
    c.graph_slide(prs, "Controle de Fluxo", "Edges Condicionais: Roteando Dinamicamente",
                  "Uma função lê o estado e decide para qual nó (ou END) seguir.",
                  [(1.25, 4.25, 0.48, "START", "", g.C_CARD_DARK),
                   (2.85, 4.25, 0.56, "node", "classificar", BL),
                   (5.15, 2.55, 0.54, "node", "suporte", EM),
                   (5.15, 4.25, 0.54, "node", "vendas", PU),
                   (5.15, 5.95, 0.48, "END", "fim", RO)],
                  [(0, 1, ""), (1, 2, "tecnico"), (1, 3, "compra"), (1, 4, "outro")],
                  ("router.py",
                   "from typing import Literal\n\n"
                   "def rotear(state) -> Literal[\"suporte\", \"vendas\", \"__end__\"]:\n"
                   "    t = state[\"tema\"]\n"
                   "    if t == \"tecnico\":\n        return \"suporte\"\n"
                   "    if t == \"compra\":\n        return \"vendas\"\n    return END\n\n"
                   "g.add_conditional_edges(\"classificar\", rotear)\n"
                   "# ou com mapa explícito:\n"
                   "g.add_conditional_edges(\"classificar\", rotear,\n"
                   "    {\"suporte\": \"suporte\", \"vendas\": \"vendas\", \"__end__\": END})", PY),
                  [("Retorne o nome ", "do próximo nó, END ou uma lista de destinos."),
                   ("Literal ", "documenta todos os ramos para visualização do grafo."),
                   ("A função é ", "pura: apenas inspeciona o estado atual.")],
                  "Roteamento por conteúdo")

    c.code_slide(prs, "Controle de Fluxo", "Command: Atualizar Estado e Navegar Juntos",
                 "Combine update + goto em um único retorno do nó.", [
        ("command.py", "from typing import Literal\nfrom langgraph.types import Command\n\n"
         "def revisar(state) -> Command[Literal[\"publicar\", \"reescrever\"]]:\n"
         "    nota = avaliar(state[\"texto\"])\n"
         "    destino = \"publicar\" if nota >= 7 else \"reescrever\"\n"
         "    return Command(\n        update={\"nota\": nota},\n        goto=destino,\n    )\n\n"
         "g.add_node(\"revisar\", revisar)\n"
         "# sem add_conditional_edges: o nó decide\n\n"
         "# goto para vários nós / sair do subgrafo:\n"
         "Command(goto=[\"a\", \"b\"])\nCommand(goto=\"x\", graph=Command.PARENT)", PY)],
                 [("Command ", "elimina a aresta condicional separada."),
                  ("Anote o retorno ", "com Command[Literal[...]] para desenhar o grafo."),
                  ("graph=PARENT ", "navega no grafo pai (handoffs)."),
                  ("Use edges ", "condicionais quando o roteamento for pura leitura.")])

    c.code_slide(prs, "Controle de Fluxo", "Send: Map-Reduce Dinâmico",
                 "Dispare N execuções paralelas de um nó, cada uma com seu próprio input.", [
        ("send.py", "import operator\nfrom typing import Annotated, TypedDict\nfrom langgraph.types import Send\n\n"
         "class Geral(TypedDict):\n    temas: list[str]\n"
         "    piadas: Annotated[list[str], operator.add]\n    melhor: str\n\n"
         "class Um(TypedDict):\n    tema: str\n\n"
         "def distribuir(s: Geral):\n    return [Send(\"gerar\", {\"tema\": t}) for t in s[\"temas\"]]\n"
         "def gerar(s: Um):\n    return {\"piadas\": [llm(s[\"tema\"])]}\n"
         "def escolher(s: Geral):\n    return {\"melhor\": s[\"piadas\"][0]}\n\n"
         "g.add_conditional_edges(START, distribuir, [\"gerar\"])\n"
         "g.add_edge(\"gerar\", \"escolher\")   # fan-in / reduce\n"
         "g.add_edge(\"escolher\", END)", PY)],
                 [("Send(nó, estado) ", "cria uma tarefa paralela."),
                  ("Número de ramos ", "é decidido em runtime."),
                  ("Reducer ", "agrega os resultados antes do nó escolher."),
                  ("Ideal para: ", "resumos por documento, pesquisa por subtópico, etc.")])

    c.code_slide(prs, "Controle de Fluxo", "Loops, Ciclos e recursion_limit",
                 "Ciclos são o que diferencia o LangGraph — e exigem condição de parada.", [
        ("loop.py", "def gerar(state):\n    return {\"texto\": llm(state[\"tema\"]),\n            \"tentativas\": state[\"tentativas\"] + 1}\n\n"
         "def criticar(state) -> Literal[\"gerar\", \"__end__\"]:\n"
         "    if aprovado(state[\"texto\"]) or state[\"tentativas\"] >= 3:\n        return END\n    return \"gerar\"\n\n"
         "g.add_edge(START, \"gerar\")\ng.add_conditional_edges(\"gerar\", criticar)\n\n"
         "from langgraph.errors import GraphRecursionError\n"
         "try:\n    app.invoke(inp, {\"recursion_limit\": 10})\n"
         "except GraphRecursionError:\n    ...  # limite de super-steps estourado", PY)],
                 [("recursion_limit ", "padrão: 25 super-steps."),
                  ("Sempre ", "tenha contador ou critério de parada."),
                  ("GraphRecursionError ", "protege contra loops infinitos."),
                  ("Padrão ", "reflexão: gerar → criticar → regerar.")])

    c.code_slide(prs, "Controle de Fluxo", "Subgrafos: Compondo Grafos",
                 "Um grafo compilado pode ser usado como nó de outro grafo.", [
        ("subgrafo.py", "class Sub(TypedDict):\n    texto: str\n    resumo: str\n\n"
         "sb = StateGraph(Sub)\nsb.add_node(\"resumir\", resumir)\nsb.add_edge(START, \"resumir\")\n"
         "sub_app = sb.compile()\n\n"
         "# Caso 1: schemas compartilham chaves -> adicione direto\n"
         "pai = StateGraph(Pai)\npai.add_node(\"resumo\", sub_app)\n\n"
         "# Caso 2: schemas diferentes -> função de adaptação\n"
         "def chamar_sub(state: Pai):\n"
         "    out = sub_app.invoke({\"texto\": state[\"doc\"]})\n"
         "    return {\"resumo_final\": out[\"resumo\"]}\n"
         "pai.add_node(\"resumo\", chamar_sub)", PY)],
                 [("Encapsulamento: ", "times independentes por subgrafo."),
                  ("Chaves em comum ", "são passadas automaticamente."),
                  ("Checkpointer ", "do pai é propagado ao filho."),
                  ("stream(subgraphs=True) ", "mostra eventos internos.")])

    c.code_slide(prs, "Controle de Fluxo", "Paralelismo: Fan-out e Fan-in",
                 "Nós sem dependência entre si rodam no mesmo super-step.", [
        ("paralelo.py", "class State(TypedDict):\n    q: str\n    fontes: Annotated[list[str], operator.add]\n    final: str\n\n"
         "def web(s):   return {\"fontes\": [buscar_web(s[\"q\"])]}\n"
         "def wiki(s):  return {\"fontes\": [buscar_wiki(s[\"q\"])]}\n"
         "def banco(s): return {\"fontes\": [buscar_sql(s[\"q\"])]}\n"
         "def juntar(s): return {\"final\": sintetizar(s[\"fontes\"])}\n\n"
         "for n in (web, wiki, banco):\n    g.add_node(n)\n    g.add_edge(START, n.__name__)   # fan-out\n"
         "g.add_node(juntar)\n"
         "g.add_edge([\"web\", \"wiki\", \"banco\"], \"juntar\")  # fan-in", PY)],
                 [("Super-step: ", "todos os nós ativos rodam juntos."),
                  ("Reducer ", "é obrigatório nas chaves escritas em paralelo."),
                  ("Lista de origens ", "sincroniza antes do próximo nó."),
                  ("Com async ", "a latência = o nó mais lento.")])

    c.code_slide(prs, "Controle de Fluxo", "Functional API: @entrypoint e @task",
                 "Orquestre fluxos imperativos em Python puro mantendo checkpoint, HITL e streaming.", [
        ("functional_api.py", "from langgraph.func import entrypoint, task\n"
         "from langgraph.checkpoint.memory import InMemorySaver\n"
         "from langgraph.types import interrupt\n\n"
         "@task\ndef gerar_rascunho(tema: str) -> str:\n"
         "    return llm.invoke(f\"Escreva sobre {tema}\").content\n\n"
         "@entrypoint(checkpointer=InMemorySaver())\ndef fluxo(tema: str) -> str:\n"
         "    texto = gerar_rascunho(tema).result()   # tarefa persistida\n"
         "    if interrupt({\"aprovar\": texto}) == \"sim\":\n"
         "        return texto\n"
         "    return \"Cancelado\"\n\n"
         "# mesma interface invoke/stream com thread_id!\n"
         "fluxo.invoke(\"LangGraph\", {\"configurable\": {\"thread_id\": \"f1\"}})", PY)],
                 [("Sem boilerplate ", "de StateGraph quando o fluxo é linear ou Python puro."),
                  ("@task ", "isola efeitos colaterais e grava resultado no checkpoint."),
                  ("Retomada exata: ", "ao resumir um interrupt, tasks já concluídas não reexecutam."),
                  ("Escolha: ", "use StateGraph para topologias ricas; Functional API para código direto.")])

    # ---------------- 4. AGENTES
    c.section_slide(prs, 4, "Agentes", "Construa agentes ReAct, ferramentas, MCP, saída estruturada, RAG agêntico e multiagentes.",
                    ["Tools, MCP e with_structured_output", "ReAct do zero e ToolNode", "create_react_agent (prebuilt)", "RAG agêntico e padrão Supervisor"]); mark()
    c.code_slide(prs, "Agentes", "Tools e Tool Calling",
                 "Ferramentas são funções Python anotadas; o modelo decide quando chamá-las.", [
        ("tools.py", "from langchain_core.tools import tool\nfrom langchain.chat_models import init_chat_model\n\n"
         "@tool\ndef somar(a: int, b: int) -> int:\n    \"\"\"Soma dois números inteiros.\"\"\"\n    return a + b\n\n"
         "@tool\ndef clima(cidade: str) -> str:\n    \"\"\"Retorna o clima atual de uma cidade.\"\"\"\n    return f\"{cidade}: 24°C, sol\"\n\n"
         "tools = [somar, clima]\nllm = init_chat_model(\"openai:gpt-4o-mini\")\nllm_tools = llm.bind_tools(tools)\n\n"
         "r = llm_tools.invoke(\"Quanto é 2+3?\")\nprint(r.tool_calls)\n"
         "# [{'name': 'somar', 'args': {'a': 2, 'b': 3}, 'id': '...'}]", PY)],
                 [("Docstring + type hints ", "viram o schema da tool."),
                  ("bind_tools ", "informa as ferramentas ao modelo."),
                  ("tool_calls ", "contém nome, args e id."),
                  ("O modelo só pede; ", "quem executa é o seu grafo.")])

    c.code_slide(prs, "Agentes", "Integrando Ferramentas via MCP (Model Context Protocol)",
                 "Conecte servidores MCP locais ou remotos como tools nativas no LangGraph.", [
        ("mcp_agent.py", "from langchain_mcp_adapters.client import MultiServerMCPClient\n"
         "from langgraph.prebuilt import create_react_agent\n\n"
         "client = MultiServerMCPClient({\n"
         "    \"matematica\": {\n"
         "        \"command\": \"python\",\n"
         "        \"args\": [\"math_server.py\"],\n"
         "        \"transport\": \"stdio\",\n"
         "    },\n"
         "    \"neo4j\": {\n"
         "        \"url\": \"http://localhost:8000/mcp\",\n"
         "        \"transport\": \"streamable_http\",\n"
         "    },\n"
         "})\n\n"
         "tools = await client.get_tools()\n"
         "agente = create_react_agent(\"openai:gpt-4o-mini\", tools)\n"
         "r = await agente.ainvoke({\"messages\": [(\"user\", \"Liste os nós\")]})", PY)],
                 [("Padrão aberto: ", "reaproveite servidores MCP (GitHub, Postgres, Neo4j, Slack) sem reescrever tools."),
                  ("langchain-mcp-adapters ", "converte tools MCP em BaseTool compatível com ToolNode."),
                  ("Transportes: ", "stdio para processos locais e streamable_http para servidores remotos."),
                  ("Qualquer topologia: ", "use as tools em bind_tools, ToolNode ou create_react_agent.")])

    c.code_slide(prs, "Agentes", "Saída Estruturada com with_structured_output",
                 "Garanta JSON tipado com Pydantic para roteadores, graders e extrações.", [
        ("structured.py", "from typing import Literal\nfrom pydantic import BaseModel, Field\n\n"
         "class Avaliacao(BaseModel):\n"
         "    relevante: bool = Field(description=\"Docs respondem à pergunta?\")\n"
         "    proximo: Literal[\"gerar\", \"reescrever\"]\n"
         "    motivo: str\n\n"
         "grader = llm.with_structured_output(Avaliacao)\n\n"
         "def avaliar(state: State):\n"
         "    res: Avaliacao = grader.invoke(state[\"pergunta\"])\n"
         "    return Command(update={\"motivo\": res.motivo}, goto=res.proximo)", PY)],
                 [("Pydantic ", "vira o schema JSON enviado ao modelo."),
                  ("Retorno tipado: ", "acesse atributos direto (res.relevante, res.proximo)."),
                  ("Base ideal ", "para roteamento determinístico, RAG agêntico e supervisores."),
                  ("Combine com ", "Command[Literal[...]] para validar destinos.")])

    c.graph_slide(prs, "Agentes", "Agente ReAct do Zero (1/2): Topologia",
                  "O loop clássico: raciocinar → agir → observar.",
                  [(1.35, 4.2, 0.52, "START", "", g.C_CARD_DARK),
                   (3.15, 4.2, 0.60, "node", "agente", BL),
                   (5.15, 2.7, 0.58, "node", "tools", EM),
                   (5.15, 5.7, 0.52, "END", "", RO)],
                  [(0, 1, ""), (2, 1, ""), (1, 2, "tool_calls"), (1, 3, "resposta")],
                  ("topologia.py",
                   "# 1. agente: chama o LLM com o histórico\n"
                   "# 2. se houver tool_calls -> nó tools\n"
                   "# 3. tools executa e volta ao agente\n"
                   "# 4. sem tool_calls -> END\n\n"
                   "g.add_edge(START, \"agente\")\n"
                   "g.add_conditional_edges(\n    \"agente\", decidir, [\"tools\", END])\n"
                   "g.add_edge(\"tools\", \"agente\")", PY),
                  [("Ciclo: ", "agente ⇄ tools até não haver mais chamadas."),
                   ("Estado: ", "apenas a lista de mensagens.")], "Loop ReAct")

    c.code_slide(prs, "Agentes", "Agente ReAct do Zero (2/2): Implementação",
                 "Menos de 30 linhas para um agente funcional com ferramentas.", [
        ("react.py", "from langchain_core.messages import ToolMessage\n\n"
         "mapa = {t.name: t for t in tools}\n\n"
         "def agente(state: MessagesState):\n    r = llm_tools.invoke(state[\"messages\"])\n    return {\"messages\": [r]}\n\n"
         "def executar_tools(state: MessagesState):\n    saida = []\n"
         "    for call in state[\"messages\"][-1].tool_calls:\n"
         "        res = mapa[call[\"name\"]].invoke(call[\"args\"])\n"
         "        saida.append(ToolMessage(str(res), tool_call_id=call[\"id\"]))\n    return {\"messages\": saida}\n\n"
         "def decidir(state: MessagesState):\n    ultima = state[\"messages\"][-1]\n"
         "    return \"tools\" if ultima.tool_calls else END\n\n"
         "g.add_node(\"agente\", agente)\ng.add_node(\"tools\", executar_tools)", PY)],
                 [("tool_call_id ", "liga o resultado à chamada."),
                  ("Estado cresce ", "a cada iteração (add_messages)."),
                  ("decidir ", "inspeciona a última AIMessage."),
                  ("Próximo slide: ", "o ToolNode faz isto por você.")])

    c.code_slide(prs, "Agentes", "ToolNode, tools_condition e Erros em Tools",
                 "Componentes prebuilt substituem o loop repetitivo e tratam falhas de ferramentas.", [
        ("toolnode.py", "from langgraph.prebuilt import ToolNode, tools_condition\n"
         "from langgraph.graph import StateGraph, MessagesState, START\n\n"
         "def erro_tool(e: Exception) -> str:\n"
         "    return f\"Falha na ferramenta: {e}. Tente outros parâmetros.\"\n\n"
         "def agente(state: MessagesState):\n    return {\"messages\": [llm_tools.invoke(state[\"messages\"])]}\n\n"
         "g = StateGraph(MessagesState)\n"
         "g.add_node(\"agente\", agente)\n"
         "g.add_node(\"tools\", ToolNode(tools, handle_tool_errors=erro_tool))\n\n"
         "g.add_edge(START, \"agente\")\n"
         "g.add_conditional_edges(\"agente\", tools_condition)\n"
         "g.add_edge(\"tools\", \"agente\")\n\napp = g.compile()", PY)],
                 [("ToolNode ", "executa tool calls em paralelo."),
                  ("handle_tool_errors ", "devolve o erro ao LLM como ToolMessage para autocorreção."),
                  ("tools_condition ", "→ \"tools\" ou END."),
                  ("Você mantém ", "o controle: insira nós extras no loop.")])

    c.code_slide(prs, "Agentes", "Atalho Prebuilt: create_react_agent",
                 "Para agentes padrão, uma chamada basta — com memória e prompt de sistema.", [
        ("prebuilt.py", "from langgraph.prebuilt import create_react_agent\n"
         "from langgraph.checkpoint.memory import InMemorySaver\n\n"
         "agente = create_react_agent(\n"
         "    model=\"openai:gpt-4o-mini\",\n"
         "    tools=[somar, clima],\n"
         "    prompt=\"Você é um assistente conciso. Responda em PT-BR.\",\n"
         "    checkpointer=InMemorySaver(),\n)\n\n"
         "cfg = {\"configurable\": {\"thread_id\": \"t1\"}}\n"
         "r = agente.invoke(\n    {\"messages\": [(\"user\", \"Soma 4 e 5\")]}, cfg)\n"
         "print(r[\"messages\"][-1].content)\n\n"
         "# LangChain v1: langchain.agents.create_agent", PY)],
                 [("Aceita ", "modelo por string ou instância."),
                  ("pre_model_hook ", "e post_model_hook para guardrails."),
                  ("response_format ", "para saída estruturada."),
                  ("Na v1 ", "o sucessor é langchain.agents.create_agent.")], "Atenção")

    c.graph_slide(prs, "Agentes", "Padrão: RAG Agêntico com Auto-correção",
                  "O agente recupera, avalia relevância dos documentos e reformula a busca se necessário.",
                  [(1.25, 2.55, 0.46, "START", "", g.C_CARD_DARK),
                   (2.95, 2.55, 0.54, "node", "buscar", EM),
                   (5.45, 2.55, 0.54, "node", "avaliar", AM),
                   (2.95, 4.45, 0.54, "node", "reescrever", PU),
                   (5.45, 4.45, 0.54, "node", "gerar", BL),
                   (5.45, 6.10, 0.46, "END", "fim", RO)],
                  [(0, 1, ""), (1, 2, ""), (2, 3, "ruim"), (3, 1, "nova q"), (2, 4, "bom"), (4, 5, "")],
                  ("rag_agentico.py",
                   "def avaliar(s) -> Literal[\"gerar\", \"reescrever\"]:\n"
                   "    ok = grader.invoke({\"q\": s[\"pergunta\"], \"docs\": s[\"docs\"]})\n"
                   "    if ok.relevante or s[\"tentativas\"] >= 3:\n        return \"gerar\"\n    return \"reescrever\"\n\n"
                   "def reescrever(s):\n    nova = llm.invoke(f\"Melhore: {s['pergunta']}\")\n"
                   "    return {\"pergunta\": nova.content, \"tentativas\": s[\"tentativas\"] + 1}\n\n"
                   "g.add_conditional_edges(\"avaliar\", avaliar)\n"
                   "g.add_edge(\"reescrever\", \"buscar\")", PY),
                  [("Grader ", "LLM com saída estruturada valida os chunks recuperados."),
                   ("Contador tentativas ", "evita loops infinitos quando a base não tem resposta."),
                   ("Base: ", "Corrective RAG (CRAG) / Self-RAG.")],
                  "Self-corrective RAG")

    c.graph_slide(prs, "Agentes", "Multiagente: Padrão Supervisor",
                  "Um agente coordenador delega para especialistas e consolida as respostas.",
                  [(3.15, 2.55, 0.62, "node", "supervisor", PU),
                   (1.25, 5.25, 0.56, "agent", "pesquisa", EM),
                   (3.15, 5.85, 0.56, "agent", "código", BL),
                   (5.05, 5.25, 0.56, "agent", "revisor", AM),
                   (5.55, 2.55, 0.48, "END", "fim", RO)],
                  [(0, 1, ""), (1, 0, ""), (0, 2, ""), (2, 0, ""), (0, 3, ""), (3, 0, ""), (0, 4, "fim")],
                  ("supervisor.py",
                   "from typing import Literal\nfrom langgraph.types import Command\n\n"
                   "def supervisor(s) -> Command[Literal[\n        \"pesquisa\", \"codigo\", \"revisor\", \"__end__\"]]:\n"
                   "    d = router_llm.invoke(s[\"messages\"])\n"
                   "    return Command(goto=d.proximo)\n\n"
                   "def pesquisa(s) -> Command[Literal[\"supervisor\"]]:\n"
                   "    r = agente_pesquisa.invoke(s)\n"
                   "    return Command(update={\"messages\": r[\"messages\"]},\n                   goto=\"supervisor\")", PY),
                  [("Cada especialista ", "pode ser um subgrafo."),
                   ("Pronto: ", "pip install langgraph-supervisor.")], "Topologia hierárquica")

    c.table_slide(prs, "Agentes", "Arquiteturas Multiagente: Comparativo",
                  "Escolha o padrão pela necessidade de controle vs. autonomia.", [
        ["Padrão", "Como funciona", "Quando usar"],
        ["Supervisor", "Um agente central roteia e agrega", "Tarefas com etapas claras"],
        ["Swarm / Handoff", "Agentes passam o controle entre si (Command)", "Conversas multi-especialidade"],
        ["Hierárquico", "Supervisores de supervisores", "Sistemas grandes, times de agentes"],
        ["Network", "Qualquer agente chama qualquer outro", "Exploração aberta (difícil de depurar)"],
        ["Plan-and-Execute", "Planejador cria passos; executor os cumpre", "Tarefas longas e previsíveis"],
        ["Reflexão", "Gerador + crítico em ciclo", "Qualidade de texto/código"],
    ], [2.6, 5.4, 4.13],
        footnote=[("Dica: ", "menos agentes e mais ferramentas costuma ser mais barato, rápido e fácil de depurar.")])

    # ---------------- 5. PERSISTÊNCIA E HITL
    c.section_slide(prs, 5, "Persistência e HITL", "Dê memória durável ao agente, pause para aprovação humana e transmita tokens.",
                    ["Checkpointers e threads", "Time travel e fork de estado", "interrupt() e padrões HITL", "Store entre threads e streaming"]); mark()
    c.code_slide(prs, "Persistência", "Checkpointers e Threads: Memória de Conversa",
                 "Com um checkpointer, cada super-step é salvo; a thread_id identifica a conversa.", [
        ("memoria.py", "from langgraph.checkpoint.memory import InMemorySaver\n"
         "from langgraph.checkpoint.sqlite import SqliteSaver\n"
         "from langgraph.checkpoint.postgres import PostgresSaver\n\n"
         "app = g.compile(checkpointer=InMemorySaver())\n\n"
         "cfg = {\"configurable\": {\"thread_id\": \"cliente-42\"}}\n"
         "app.invoke({\"messages\": [(\"user\", \"Meu nome é Rui\")]}, cfg)\n"
         "r = app.invoke({\"messages\": [(\"user\", \"Qual é meu nome?\")]}, cfg)\n"
         "# -> \"Seu nome é Rui\"\n\n"
         "# outra thread = outra memória\n"
         "app.invoke(inp, {\"configurable\": {\"thread_id\": \"cliente-7\"}})\n\n"
         "# produção:\nwith PostgresSaver.from_conn_string(DB_URI) as cp:\n    cp.setup()\n    app = g.compile(checkpointer=cp)", PY)],
                 [("thread_id ", "é obrigatório com checkpointer."),
                  ("InMemory ", "para testes; SQLite p/ local; PostgresSaver / AsyncPostgresSaver em produção."),
                  ("Estado completo ", "é restaurado a cada invoke."),
                  ("Base de ", "HITL, time travel e tolerância a falhas.")])

    c.code_slide(prs, "Persistência", "Inspecionando e Viajando no Tempo",
                 "Leia, edite e reexecute estados anteriores para depurar ou corrigir o rumo.", [
        ("time_travel.py", "cfg = {\"configurable\": {\"thread_id\": \"t1\"}}\n\n"
         "# estado atual\nsnap = app.get_state(cfg)\nprint(snap.values, snap.next)\n\n"
         "# histórico completo (mais recente primeiro)\n"
         "hist = list(app.get_state_history(cfg))\nantigo = hist[3]\n\n"
         "# reexecutar a partir de um checkpoint (fork)\n"
         "app.invoke(None, antigo.config)\n\n"
         "# editar o estado manualmente\n"
         "app.update_state(cfg, {\"nota\": 10}, as_node=\"revisar\")", PY)],
                 [("StateSnapshot: ", "values, next, config, metadata."),
                  ("invoke(None, cfg) ", "retoma ou reexecuta."),
                  ("update_state ", "cria um novo checkpoint."),
                  ("Útil para ", "debug, correções e what-if.")])

    c.code_slide(prs, "Persistência", "Humano no Loop com interrupt()",
                 "Pause o grafo para pedir aprovação e retome com a resposta do usuário.", [
        ("hitl.py", "from langgraph.types import interrupt, Command\n\n"
         "def aprovar(state) -> Command[Literal[\"enviar\", \"cancelar\"]]:\n"
         "    decisao = interrupt({\n        \"pergunta\": \"Enviar este e-mail?\",\n        \"rascunho\": state[\"email\"],\n    })\n"
         "    return Command(goto=\"enviar\" if decisao == \"sim\" else \"cancelar\")\n\n"
         "app = g.compile(checkpointer=InMemorySaver())\ncfg = {\"configurable\": {\"thread_id\": \"h1\"}}\n\n"
         "r = app.invoke(inp, cfg)\nprint(r[\"__interrupt__\"])   # payload exibido ao humano\n\n"
         "app.invoke(Command(resume=\"sim\"), cfg)   # retoma", PY)],
                 [("interrupt ", "pausa e salva o estado."),
                  ("Command(resume=…) ", "devolve o valor ao interrupt."),
                  ("O nó reinicia ", "do começo: evite efeitos colaterais antes do interrupt."),
                  ("Exige ", "checkpointer e thread_id.")])

    c.cards_slide(prs, "Persistência", "Padrões de Humano no Loop",
                  "interrupt() cobre vários cenários além da simples aprovação.", [
        ("Aprovar / Rejeitar", "Antes de ações sensíveis (pagamentos, e-mails, deploys), peça confirmação.", CY, "interrupt({\"ok?\": acao})"),
        ("Editar estado", "O humano corrige um rascunho; o valor retornado entra no estado.", BL, "novo = interrupt(rascunho)"),
        ("Revisar tool call", "Mostre os argumentos da ferramenta e permita alterá-los antes de executar.", PU, "args = interrupt(call.args)"),
        ("Entrada adicional", "O agente pede dados que faltam (ex.: CPF, data) no meio do fluxo.", EM, "dado = interrupt(\"Qual data?\")"),
        ("Interrupt estático", "interrupt_before / interrupt_after no compile, útil em depuração.", AM, "g.compile(\n interrupt_before=[\"tools\"])"),
        ("Múltiplos interrupts", "Vários interrupts no mesmo nó são retomados na ordem de chamada.", RO, "a = interrupt(\"Passo A?\")\nb = interrupt(\"Passo B?\")"),
    ], code_lang=PY)

    c.code_slide(prs, "Persistência", "Memória de Longo Prazo: Store",
                 "Checkpointers guardam uma thread; o Store compartilha conhecimento entre threads.", [
        ("store.py", "from langgraph.store.memory import InMemoryStore\nfrom langgraph.store.base import BaseStore\n\n"
         "store = InMemoryStore()\napp = g.compile(checkpointer=cp, store=store)\n\n"
         "def lembrar(state, config, *, store: BaseStore):\n"
         "    uid = config[\"configurable\"][\"user_id\"]\n    ns = (\"memorias\", uid)\n\n"
         "    # gravar\n    store.put(ns, \"pref-1\", {\"fato\": \"prefere respostas curtas\"})\n\n"
         "    # buscar\n    itens = store.search(ns, query=\"estilo de resposta\", limit=3)\n"
         "    contexto = [i.value[\"fato\"] for i in itens]\n    return {\"contexto\": contexto}", PY)],
                 [("Namespace ", "tupla (ex.: user_id) organiza dados."),
                  ("Entre threads: ", "preferências persistem."),
                  ("Busca semântica ", "com embeddings (index)."),
                  ("Produção: ", "PostgresStore.")])

    c.table_slide(prs, "Persistência", "Streaming: Modos de Saída",
                  "stream_mode define o que você recebe enquanto o grafo executa.", [
        ["stream_mode", "O que emite", "Uso típico"],
        ["values", "Estado completo após cada passo", "Debug / UIs simples"],
        ["updates", "Só o delta de cada nó", "Mostrar progresso por etapa"],
        ["messages", "Tokens do LLM + metadados", "Chat com digitação em tempo real"],
        ["custom", "Dados emitidos via get_stream_writer()", "Barras de progresso, logs"],
        ["debug", "Eventos detalhados de tarefas", "Diagnóstico profundo"],
    ], [2.3, 5.0, 4.83], mono_cols=(0,),
        footnote=[("Exemplo: ", "for chunk in app.stream(inp, cfg, stream_mode=[\"updates\", \"messages\"], subgraphs=True): ...")])

    # ---------------- 6. PRODUÇÃO
    c.section_slide(prs, 6, "Produção", "Prepare seu agente para escala com resiliência, observabilidade, deploy, testes e prática.",
                    ["RetryPolicy, CachePolicy e fallbacks", "LangSmith e LangGraph Studio", "Deploy com langgraph.json e SDK", "Testes, boas práticas e exercícios"]); mark()
    c.code_slide(prs, "Produção", "Resiliência: RetryPolicy, Cache e Erros",
                 "Políticas por nó tornam chamadas instáveis (APIs, LLMs) mais confiáveis.", [
        ("resiliencia.py", "from langgraph.types import RetryPolicy, CachePolicy\n"
         "from langgraph.cache.memory import InMemoryCache\n\n"
         "g.add_node(\n    \"chamar_api\", chamar_api,\n"
         "    retry_policy=RetryPolicy(\n        max_attempts=4,\n        initial_interval=1.0,\n        backoff_factor=2.0,\n"
         "        retry_on=(TimeoutError, ConnectionError)),\n)\n\n"
         "g.add_node(\n    \"embeddings\", gerar_emb,\n    cache_policy=CachePolicy(ttl=3600))\n\n"
         "app = g.compile(cache=InMemoryCache())\n\n"
         "# fallback do modelo\nllm = principal.with_fallbacks([reserva])", PY)],
                 [("RetryPolicy ", "com backoff exponencial."),
                  ("CachePolicy ", "evita recomputar nós caros."),
                  ("with_fallbacks ", "troca de modelo em falha."),
                  ("Checkpoints ", "retomam a partir do último passo concluído.")])

    c.cards_slide(prs, "Produção", "Observabilidade: LangSmith e LangGraph Studio",
                  "Agentes são não determinísticos: você precisa enxergar cada passo.", [
        ("Tracing no LangSmith", "Cada nó, chamada de LLM e tool vira um span com entrada, saída, latência e custo.", CY, "export LANGSMITH_TRACING=true", "plain"),
        ("LangGraph Studio", "IDE visual: veja o grafo executar, pause, edite estado e reexecute de qualquer nó.", BL, "langgraph dev", "plain"),
        ("Avaliação", "Crie datasets e avalie trajetórias e respostas com evaluators automáticos ou LLM-as-judge.", PU, "evaluate(target, data=ds)"),
        ("Visualização", "Exporte a topologia como Mermaid ou PNG para documentação.", EM, "app.get_graph()\n .draw_mermaid_png()"),
        ("Metadados e tags", "Marque execuções com run_name, tags e metadata para filtrar depois.", AM, "{\"tags\": [\"prod\"]}"),
        ("Custos e latência", "Painéis agregam tokens, custo e p95 por nó para achar gargalos.", RO, "# Painel: tokens, custo/run, p95"),
    ], code_lang=PY)

    c.code_slide(prs, "Produção", "Deploy: langgraph.json, CLI e Servidor",
                 "Empacote o grafo e exponha uma API com threads, runs e streaming prontos.", [
        ("langgraph.json", "{\n  \"dependencies\": [\".\"],\n  \"graphs\": {\n    \"agente\": \"./src/agente.py:app\"\n  },\n"
         "  \"env\": \".env\"\n}\n\n"
         "# Desenvolvimento local com hot reload:\n# $ langgraph dev\n\n"
         "# Build e execução em containers:\n# $ langgraph build -t meu-agente\n# $ langgraph up", "plain"),
        ("cliente_sdk.py", "from langgraph_sdk import get_client\n\n"
         "client = get_client(url=\"http://localhost:2024\")\n\n"
         "# cria uma thread persistida no servidor\n"
         "thread = await client.threads.create()\n\n"
         "async for ev in client.runs.stream(\n"
         "    thread[\"thread_id\"],\n"
         "    \"agente\",\n"
         "    input={\"messages\": [(\"user\", \"Olá!\")]},\n"
         "    stream_mode=\"updates\",\n):\n    print(ev.event, ev.data)", PY)],
                 [("Servidor pronto: ", "API REST com threads, runs, store, filas e webhooks."),
                  ("Persistência ", "gerenciada com Postgres + Redis para escala horizontal."),
                  ("Opções de deploy: ", "LangSmith Deployment, self-hosted Docker ou FastAPI próprio.")])

    c.code_slide(prs, "Produção", "Testando Grafos e Nós",
                 "Nós são funções puras: teste-os isolados e teste o grafo com LLM falso.", [
        ("test_agente.py", "import pytest\nfrom langgraph.checkpoint.memory import InMemorySaver\n"
         "from langchain_core.language_models.fake_chat_models import (\n    GenericFakeChatModel,\n)\nfrom langchain_core.messages import AIMessage\n\n"
         "def test_no_isolado():\n    assert contar({\"tentativas\": 1}) == {\"tentativas\": 2}\n\n"
         "def test_grafo_completo():\n    fake = GenericFakeChatModel(messages=iter([AIMessage(\"ok\")]))\n"
         "    app = construir(llm=fake).compile(checkpointer=InMemorySaver())\n"
         "    r = app.invoke({\"messages\": [(\"user\", \"oi\")]},\n                   {\"configurable\": {\"thread_id\": \"t\"}})\n"
         "    assert r[\"messages\"][-1].content == \"ok\"\n\n"
         "# teste um nó dentro do grafo:\napp.nodes[\"contar\"].invoke(estado)", PY)],
                 [("Injete o LLM ", "via parâmetro da fábrica do grafo."),
                  ("Fake models ", "dão testes rápidos e determinísticos."),
                  ("Evals ", "(LangSmith) cobrem a qualidade."),
                  ("Teste ", "o roteamento: cada ramo deve ser alcançável.")])

    c.table_slide(prs, "Produção", "Boas Práticas e Anti-padrões",
                  "Lições recorrentes de agentes em produção.", [
        ["Prática", "Faça", "Evite"],
        ["Estado", "Mantenha pequeno e tipado", "Guardar blobs/arquivos grandes no estado"],
        ["Nós", "Uma responsabilidade por nó", "Nós gigantes com várias etapas"],
        ["Loops", "Contador + recursion_limit", "Ciclos sem condição de parada"],
        ["Efeitos colaterais", "Idempotência; após o interrupt", "Escrever em sistemas antes do interrupt"],
        ["Tools", "Descrições claras, poucas tools", "Dezenas de tools ambíguas"],
        ["Segredos", "Via config/ambiente", "Chaves dentro do estado (vão para o checkpoint)"],
        ["Persistência", "Postgres + limpeza de threads", "InMemorySaver em produção"],
    ], [2.4, 4.9, 4.83],
        footnote=[("Lembre: ", "tudo que está no estado é gravado em cada checkpoint — evite dados sensíveis e payloads enormes.")])

    c.table_slide(prs, "Referência", "Cheatsheet LangGraph",
                  "Os comandos essenciais em uma tela.", [
        ["Objetivo", "API", "Exemplo"],
        ["Criar grafo", "StateGraph", "StateGraph(State)"],
        ["Adicionar nó", "add_node", "g.add_node(\"n\", fn)"],
        ["Aresta fixa", "add_edge", "g.add_edge(\"a\", \"b\")"],
        ["Aresta condicional", "add_conditional_edges", "g.add_conditional_edges(\"a\", fn)"],
        ["Navegar + atualizar", "Command", "Command(update={}, goto=\"b\")"],
        ["Paralelo dinâmico", "Send", "Send(\"n\", {\"x\": 1})"],
        ["Reducer", "Annotated", "Annotated[list, operator.add]"],
        ["Persistir", "checkpointer", "g.compile(checkpointer=cp)"],
        ["Pausar / retomar", "interrupt / resume", "Command(resume=valor)"],
    ], [3.0, 3.6, 5.53], mono_cols=(1, 2), fs=10.5)

    c.cards_slide(prs, "Prática", "Exercícios Propostos (LangGraph na Prática)",
                  "Implemente cada desafio em Python; cada exercício consolida um bloco da apresentação.", [
        ("1 · Estado e Reducer", "Crie um State com logs: Annotated[list[str], operator.add] e dois nós em sequência que acumulam entradas sem sobrescrever.", CY, None),
        ("2 · Roteamento Condicional", "Implemente rotear(state) -> Literal['curto', 'longo'] com add_conditional_edges decidindo pelo tamanho do texto.", BL, None),
        ("3 · Loop com Parada Segura", "Monte um ciclo gerar → revisar que encerra quando ok == True ou tentativas >= 3, protegendo com recursion_limit.", PU, None),
        ("4 · Agente com ToolNode", "Anote uma função com @tool, vincule ao modelo via bind_tools e feche o loop ReAct com ToolNode e tools_condition.", EM, None),
        ("5 · Aprovação com interrupt()", "Pause um nó sensível usando interrupt(), compile com InMemorySaver e retome a mesma thread_id via Command(resume='sim').", AM, None),
        ("6 · Map-Reduce com Send", "Dispare execuções paralelas do nó 'resumir' para cada item em state['docs'] usando Send e agregue os resumos no estado.", RO, None),
    ])

    c.cards_slide(prs, "Prática · Gabarito", "Soluções de Referência dos Exercícios",
                  "Compare sua implementação com os padrões idiomáticos do LangGraph.", [
        ("1 · Estado e Reducer", "operator.add concatena as listas devolvidas por cada nó.", CY,
         "class S(TypedDict):\n  logs: Annotated[list[str], operator.add]\ndef n1(s: S): return {\"logs\": [\"n1\"]}"),
        ("2 · Roteamento Condicional", "Literal tipa os ramos válidos para add_conditional_edges.", BL,
         "def rotear(s: S) -> Literal[\"curto\", \"longo\"]:\n  return \"curto\" if len(s[\"t\"]) < 80 \\\n         else \"longo\"\ng.add_conditional_edges(\"ler\", rotear)"),
        ("3 · Loop com Parada", "Combine contador no estado com recursion_limit na execução.", PU,
         "def seguir(s: S) -> Literal[\"gerar\", \"__end__\"]:\n  if s[\"ok\"] or s[\"n\"] >= 3: return END\n  return \"gerar\"\napp.invoke(inp, {\"recursion_limit\": 10})"),
        ("4 · Agente com ToolNode", "tools_condition envia para 'tools' quando há tool_calls ou END.", EM,
         "g.add_node(\"llm\", chamar_llm)\ng.add_node(\"tools\", ToolNode(tools))\ng.add_conditional_edges(\"llm\", tools_condition)\ng.add_edge(\"tools\", \"llm\")"),
        ("5 · Aprovação HITL", "Command(resume=...) injeta a resposta humana no interrupt().", AM,
         "ok = interrupt({\"aprovar\": s[\"acao\"]})\n# retomando na mesma thread_id:\napp.invoke(Command(resume=\"sim\"), cfg)"),
        ("6 · Map-Reduce com Send", "Um Send por documento; o reducer junta as saídas paralelas.", RO,
         "def fanout(s: S):\n  return [Send(\"resumir\", {\"d\": d})\n          for d in s[\"docs\"]]\ng.add_conditional_edges(START, fanout)"),
    ], code_lang=PY)

    closing(prs)
    skip.add(len(prs.slides))
    return skip


def footers(prs, skip):
    total = len(prs.slides)
    for i, sl in enumerate(prs.slides, 1):
        if i in skip:
            continue
        tb = sl.shapes.add_textbox(Inches(0.6), Inches(7.12), Inches(12.133), Inches(0.28))
        tf = tb.text_frame
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = f"LangGraph na Prática  •  Slide {i}/{total}"
        r.font.name = g.FONT_SANS
        r.font.size = Pt(9.5)
        r.font.color.rgb = g.C_TEXT_SUB


def main():
    prs = Presentation()
    prs.slide_width = g.SLIDE_W
    prs.slide_height = g.SLIDE_H
    skip = build(prs)
    footers(prs, skip)
    prs.save(OUTPUT)
    exportar_pdf.export_pdf(prs, OUTPUT_PDF)
    print(f"OK: {OUTPUT} e {OUTPUT_PDF} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
