"""Escreve o projeto Power BI (PBIP) do painel de vendas: modelo semântico em TMDL e a casca do relatório.

As páginas e os visuais são gerados depois por gerar-relatorio.js.

Uso:
    python _gerador/gerar_modelo.py
"""
from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
NOME = "Vendas"
MODELO = RAIZ / f"{NOME}.SemanticModel"
RELATORIO = RAIZ / f"{NOME}.Report"
MOLDE = RAIZ.parent / "powerbi-reajustes-tarifarios" / "Reajustes.Report"
EXCEL = RAIZ / "dados" / "vendas.xlsx"
TEMA_ANTIGO, TEMA_NOVO = "TarifasAzul-7c1e4a9b.json", "PainelAzul-5d2c8e1f.json"
T = "\t"


def nome_tmdl(nome: str) -> str:
    return f"'{nome}'" if any(c in nome for c in " .=:'%") else nome


def medida(nome: str, dax: str, formato: str | None = None, pasta: str | None = None, descricao: str = "") -> str:
    linhas = [f"{T}/// {descricao}"] if descricao else []
    if "\n" in dax:
        linhas.append(f"{T}measure {nome_tmdl(nome)} = ```")
        linhas += [f"{T * 3}{linha}" for linha in dax.strip("\n").split("\n")]
        linhas.append(f"{T * 3}```")
    else:
        linhas.append(f"{T}measure {nome_tmdl(nome)} = {dax}")
    if formato:
        linhas.append(f"{T * 2}formatString: {formato}")
    if pasta:
        linhas.append(f"{T * 2}displayFolder: {pasta}")
    return "\n".join(linhas) + "\n"


def coluna(nome: str, tipo: str, *, descricao: str = "", oculta: bool = False, chave: bool = False,
           formato: str | None = None, categoria: str | None = None, ordenar_por: str | None = None) -> str:
    linhas = [f"{T}/// {descricao}"] if descricao else []
    linhas.append(f"{T}column {nome_tmdl(nome)}")
    linhas.append(f"{T * 2}dataType: {tipo}")
    if oculta:
        linhas.append(f"{T * 2}isHidden")
    if chave:
        linhas.append(f"{T * 2}isKey")
    if formato:
        linhas.append(f"{T * 2}formatString: {formato}")
    if categoria:
        linhas.append(f"{T * 2}dataCategory: {categoria}")
    linhas.append(f"{T * 2}summarizeBy: none")
    linhas.append(f"{T * 2}sourceColumn: {nome}")
    if ordenar_por:
        linhas.append(f"{T * 2}sortByColumn: {nome_tmdl(ordenar_por)}")
    return "\n".join(linhas) + "\n"


def particao(nome: str, codigo_m: str) -> str:
    linhas = [f"{T}partition {nome_tmdl(nome)} = m", f"{T * 2}mode: import", f"{T * 2}source ="]
    linhas += [f"{T * 4}{linha}" for linha in codigo_m.strip("\n").split("\n")]
    return "\n".join(linhas) + "\n"


def tabela(nome: str, descricao: str, partes: list[str], propriedades: list[str] | None = None) -> str:
    cabeca = [f"/// {descricao}", f"table {nome_tmdl(nome)}"] + [f"{T}{p}" for p in (propriedades or [])]
    return "\n".join(cabeca) + "\n\n" + "\n".join(partes)


LEITURA = """let
    Fonte = Excel.Workbook(File.Contents(CaminhoArquivo), null, true),
    Planilha = Fonte{[Item="Vendas",Kind="Sheet"]}[Data],
    Cabecalho = Table.PromoteHeaders(Planilha, [PromoteAllScalars=true]),"""

TABELAS = {
    "Vendas": tabela(
        "Vendas",
        "Itens dos pedidos de venda. Grão: uma linha por produto em cada pedido.",
        [
            medida("Faturamento", "SUM ( 'Vendas'[Valor] )", r"\R\$ #,0", "Vendas", "Soma do valor vendido."),
            medida("Custo Total", "SUM ( 'Vendas'[Custo] )", r"\R\$ #,0", "Vendas", "Soma do custo dos itens vendidos."),
            medida("Margem", "[Faturamento] - [Custo Total]", r"\R\$ #,0", "Vendas", "Faturamento menos custo."),
            medida("Margem %", "DIVIDE ( [Margem], [Faturamento] )", "0.0%", "Vendas", "Margem dividida pelo faturamento."),
            medida("Pedidos", "DISTINCTCOUNT ( 'Vendas'[Pedido] )", "#,0", "Vendas", "Quantidade de pedidos distintos."),
            medida("Ticket Médio", "DIVIDE ( [Faturamento], [Pedidos] )", r"\R\$ #,0", "Vendas", "Faturamento por pedido."),
            medida("Itens Vendidos", "SUM ( 'Vendas'[Quantidade] )", "#,0", "Vendas", "Soma das quantidades vendidas."),
            medida("Clientes Ativos", "DISTINCTCOUNT ( 'Vendas'[Cliente] )", "#,0", "Vendas", "Clientes com pelo menos um pedido no período."),
            medida(
                "Faturamento Ano Anterior",
                """VAR UltimaVenda = CALCULATE ( MAX ( 'Vendas'[Data] ), REMOVEFILTERS () )
RETURN
    CALCULATE (
        [Faturamento],
        SAMEPERIODLASTYEAR ( 'Calendário'[Data] ),
        'Calendário'[Data] <= EDATE ( UltimaVenda, -12 )
    )""",
                r"\R\$ #,0", "Comparação",
                "Faturamento do mesmo período do ano anterior, limitado ao dia equivalente à última venda registrada, para comparar períodos de mesmo tamanho.",
            ),
            medida(
                "Variação %",
                """VAR Atual = [Faturamento]
VAR Anterior = [Faturamento Ano Anterior]
RETURN
    IF ( NOT ISBLANK ( Atual ) && NOT ISBLANK ( Anterior ), DIVIDE ( Atual - Anterior, Anterior ) )""",
                "+0.0%;-0.0%;0.0%", "Comparação",
                "Variação do faturamento em relação ao mesmo período do ano anterior. Em branco quando falta um dos dois valores.",
            ),
            coluna("Data", "dateTime", oculta=True, formato="Short Date", descricao="Data do pedido. Chave para o Calendário."),
            coluna("Pedido", "string", oculta=True, descricao="Número do pedido."),
            coluna("Cliente", "string", oculta=True, descricao="Chave para a tabela Cliente."),
            coluna("Vendedor", "string", oculta=True, descricao="Chave para a tabela Vendedor."),
            coluna("Produto", "string", oculta=True, descricao="Chave para a tabela Produto."),
            coluna("Quantidade", "int64", oculta=True, descricao="Quantidade vendida do item. Use a medida Itens Vendidos."),
            coluna("Valor", "decimal", oculta=True, descricao="Valor vendido do item, já com desconto. Use a medida Faturamento."),
            coluna("Custo", "decimal", oculta=True, descricao="Custo do item. Use a medida Custo Total."),
            particao("Vendas", LEITURA + """
    Selecao = Table.SelectColumns(Cabecalho, {"Data", "Pedido", "Cliente", "Vendedor", "Produto", "Quantidade", "Valor", "Custo"}),
    Tipos = Table.TransformColumnTypes(Selecao, {{"Data", type date}, {"Pedido", type text}, {"Cliente", type text}, {"Vendedor", type text}, {"Produto", type text}, {"Quantidade", Int64.Type}, {"Valor", Currency.Type}, {"Custo", Currency.Type}})
in
    Tipos"""),
        ],
    ),
    "Produto": tabela(
        "Produto",
        "Produtos vendidos e a categoria de cada um. Grão: um produto por linha.",
        [
            coluna("Produto", "string", chave=True, descricao="Nome do produto."),
            coluna("Categoria", "string", descricao="Categoria do produto."),
            particao("Produto", LEITURA + """
    Selecao = Table.SelectColumns(Cabecalho, {"Produto", "Categoria"}),
    Distintos = Table.Distinct(Selecao, {"Produto"}),
    Tipos = Table.TransformColumnTypes(Distintos, {{"Produto", type text}, {"Categoria", type text}})
in
    Tipos"""),
        ],
    ),
    "Vendedor": tabela(
        "Vendedor",
        "Vendedores. Grão: um vendedor por linha.",
        [
            coluna("Vendedor", "string", chave=True, descricao="Nome do vendedor."),
            particao("Vendedor", LEITURA + """
    Selecao = Table.SelectColumns(Cabecalho, {"Vendedor"}),
    Distintos = Table.Distinct(Selecao, {"Vendedor"}),
    Tipos = Table.TransformColumnTypes(Distintos, {{"Vendedor", type text}})
in
    Tipos"""),
        ],
    ),
    "Cliente": tabela(
        "Cliente",
        "Clientes e a localização de cada um. Grão: um cliente por linha.",
        [
            coluna("Cliente", "string", chave=True, descricao="Nome do cliente."),
            coluna("Cidade", "string", categoria="City", descricao="Cidade do cliente."),
            coluna("UF", "string", categoria="StateOrProvince", descricao="Unidade da federação do cliente."),
            particao("Cliente", LEITURA + """
    Selecao = Table.SelectColumns(Cabecalho, {"Cliente", "Cidade", "UF"}),
    Distintos = Table.Distinct(Selecao, {"Cliente"}),
    Tipos = Table.TransformColumnTypes(Distintos, {{"Cliente", type text}, {"Cidade", type text}, {"UF", type text}})
in
    Tipos"""),
        ],
    ),
    "Calendário": tabela(
        "Calendário",
        "Tabela de datas, do primeiro ao último ano com vendas. Grão: um dia por linha.",
        [
            coluna("Data", "dateTime", chave=True, formato="Short Date", descricao="Dia."),
            coluna("Ano", "int64", descricao="Ano do dia."),
            coluna("Mês Número", "int64", oculta=True, descricao="Número do mês (1 a 12), usado para ordenar o nome do mês."),
            coluna("Mês", "string", ordenar_por="Mês Número", descricao="Nome abreviado do mês."),
            particao("Calendário", LEITURA + """
    Datas = List.Transform(Cabecalho[Data], each Date.From(_)),
    Inicio = #date(Date.Year(List.Min(Datas)), 1, 1),
    Fim = #date(Date.Year(List.Max(Datas)), 12, 31),
    Dias = List.Dates(Inicio, Duration.Days(Fim - Inicio) + 1, #duration(1, 0, 0, 0)),
    Tabela = Table.FromList(Dias, Splitter.SplitByNothing(), {"Data"}),
    ComAno = Table.AddColumn(Tabela, "Ano", each Date.Year([Data]), Int64.Type),
    ComMesNumero = Table.AddColumn(ComAno, "Mês Número", each Date.Month([Data]), Int64.Type),
    Nomes = {"jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"},
    ComMes = Table.AddColumn(ComMesNumero, "Mês", each Nomes{[Mês Número] - 1}, type text),
    Tipos = Table.TransformColumnTypes(ComMes, {{"Data", type date}})
in
    Tipos"""),
        ],
        propriedades=["dataCategory: Time"],
    ),
    "Tema": tabela(
        "Tema",
        "Seletor de tema visual do relatório (Claro ou Escuro). Tabela desconectada, usada apenas pelas medidas de cor.",
        [
            medida("Modo Escuro", """IF ( SELECTEDVALUE ( 'Tema'[Opção] ) = "Escuro", 1, 0 )""", "0", "Tema", "1 quando o tema escuro está selecionado."),
            *[
                medida(nome, f'IF ( [Modo Escuro] = 1, "{escuro}", "{claro}" )', None, "Tema")
                for nome, escuro, claro in [
                    ("Cor Fundo", "#0F1720", "#F3F6FA"), ("Cor Cabeçalho", "#0B2A4A", "#003E7C"),
                    ("Cor Cartão", "#18222E", "#FFFFFF"), ("Cor Texto", "#E6EDF5", "#1F2A37"),
                    ("Cor Texto Suave", "#9AA8B8", "#5B6B7F"), ("Cor Título", "#BCE4FF", "#003E7C"),
                    ("Cor Destaque", "#6FB3E0", "#003E7C"), ("Cor Queda", "#E0705F", "#C0392B"),
                    ("Cor Cabeçalho Tabela", "#1F2B3A", "#EEF2F7"),
                ]
            ],
            medida(
                "Cor Variação",
                """VAR v = [Variação %]
RETURN
    IF ( ISBLANK ( v ), [Cor Texto], IF ( v >= 0, [Cor Destaque], [Cor Queda] ) )""",
                None, "Tema", "Cor do texto de variação: destaque para alta, vermelho para queda.",
            ),
            coluna("Opção", "string", ordenar_por="Ordem", descricao="Tema visual: Claro ou Escuro."),
            coluna("Ordem", "int64", oculta=True, descricao="Ordem de exibição das opções de tema."),
            particao("Tema", """let
    Fonte = #table(type table [Opção = text, Ordem = Int64.Type], {{"Claro", 1}, {"Escuro", 2}})
in
    Fonte"""),
        ],
    ),
}

RELACIONAMENTOS = [
    ("Vendas_Calendario", "Vendas.Data", "Calendário.Data"),
    ("Vendas_Produto", "Vendas.Produto", "Produto.Produto"),
    ("Vendas_Vendedor", "Vendas.Vendedor", "Vendedor.Vendedor"),
    ("Vendas_Cliente", "Vendas.Cliente", "Cliente.Cliente"),
]


def gravar(caminho: Path, texto: str) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(texto, encoding="utf-8", newline="\n")


def plataforma(tipo: str) -> str:
    return json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": tipo, "displayName": NOME},
        "config": {"version": "2.0", "logicalId": str(uuid.uuid4())},
    }, indent=2, ensure_ascii=False) + "\n"


def gerar_modelo() -> None:
    if MODELO.exists():
        shutil.rmtree(MODELO)
    definicao = MODELO / "definition"
    gravar(MODELO / ".platform", plataforma("SemanticModel"))
    gravar(MODELO / "definition.pbism", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2", "settings": {},
    }, indent=2) + "\n")
    gravar(definicao / "database.tmdl", f"database\n{T}compatibilityLevel: 1606\n")
    ordem = json.dumps(list(TABELAS) + ["CaminhoArquivo"], ensure_ascii=False)
    gravar(definicao / "model.tmdl", "\n".join([
        "model Model", f"{T}culture: pt-BR", f"{T}defaultPowerBIDataSourceVersion: powerBI_V3", f"{T}sourceQueryCulture: pt-BR",
        f"{T}discourageImplicitMeasures", f"{T}dataAccessOptions", f"{T * 2}legacyRedirects", f"{T * 2}returnErrorValuesAsNull", "",
        "annotation __PBI_TimeIntelligenceEnabled = 0", "", f"annotation PBI_QueryOrder = {ordem}", "",
        *[f"ref table {nome_tmdl(nome)}" for nome in TABELAS], "", "ref cultureInfo pt-BR", "",
    ]))
    gravar(definicao / "cultures" / "pt-BR.tmdl", "cultureInfo pt-BR\n\n")
    caminho = str(EXCEL)
    gravar(definicao / "expressions.tmdl", "\n".join([
        "/// Caminho completo da planilha Excel com as vendas (aba Vendas).",
        f'expression CaminhoArquivo = "{caminho}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]', "",
        f"{T}annotation PBI_ResultType = Text", "",
    ]))
    gravar(definicao / "relationships.tmdl", "\n".join(
        f"relationship {nome}\n{T}fromColumn: {de}\n{T}toColumn: {para}\n" for nome, de, para in RELACIONAMENTOS
    ))
    for nome, texto in TABELAS.items():
        gravar(definicao / "tables" / f"{nome}.tmdl", texto)


def gerar_casca_do_relatorio() -> None:
    """Copia do relatório de reajustes só o que é comum: tema, recursos e configurações. Sem páginas."""
    if not MOLDE.exists():
        print("Molde do relatório não encontrado; a casca existente em Vendas.Report foi mantida.")
        return
    if RELATORIO.exists():
        shutil.rmtree(RELATORIO)
    recursos = RELATORIO / "StaticResources"
    shutil.copytree(MOLDE / "StaticResources", recursos)
    tema = json.loads((recursos / "RegisteredResources" / TEMA_ANTIGO).read_text(encoding="utf-8"))
    tema["name"] = TEMA_NOVO
    gravar(recursos / "RegisteredResources" / TEMA_NOVO, json.dumps(tema, indent=2, ensure_ascii=False) + "\n")
    (recursos / "RegisteredResources" / TEMA_ANTIGO).unlink()

    gravar(RELATORIO / ".platform", plataforma("Report"))
    gravar(RELATORIO / "definition.pbir", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NOME}.SemanticModel"}},
    }, indent=2) + "\n")
    definicao = RELATORIO / "definition"
    definicao.mkdir(parents=True, exist_ok=True)
    shutil.copy(MOLDE / "definition" / "version.json", definicao / "version.json")
    relatorio = json.loads((MOLDE / "definition" / "report.json").read_text(encoding="utf-8"))
    relatorio["themeCollection"]["customTheme"]["name"] = TEMA_NOVO
    for pacote in relatorio["resourcePackages"]:
        for item in pacote["items"]:
            if item["name"] == TEMA_ANTIGO:
                item["name"] = item["path"] = TEMA_NOVO
    gravar(definicao / "report.json", json.dumps(relatorio, indent=2, ensure_ascii=False) + "\n")
    (definicao / "pages").mkdir(exist_ok=True)

    gravar(RAIZ / f"{NOME}.pbip", json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": f"{NOME}.Report"}}], "settings": {"enableAutoRecovery": True},
    }, indent=2) + "\n")
    gravar(RAIZ / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")


if __name__ == "__main__":
    gerar_modelo()
    gerar_casca_do_relatorio()
    print(f"Projeto escrito em {RAIZ}")
