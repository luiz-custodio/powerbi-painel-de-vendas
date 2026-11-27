"""Gera a planilha de vendas sintética que alimenta o painel (dados/vendas.xlsx).

Empresa fictícia: uma distribuidora de materiais de escritório, limpeza e
embalagens que vende para pequenos negócios. Todos os nomes, pedidos e valores
são sorteados com semente fixa; qualquer coincidência com dados reais é
acidental. O período vai de janeiro de 2025 a outubro de 2026, para o painel
poder comparar um ano com o anterior.

Uso:
    python gerar_dados.py
"""
from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

INICIO, FIM = date(2025, 1, 2), date(2026, 10, 31)

# categoria -> [(produto, preço de venda, custo como fração do preço)]
PRODUTOS = {
    "Papelaria": [
        ("Papel sulfite A4, caixa com 10 resmas", 249.00, 0.78), ("Caneta esferográfica, caixa com 50", 38.00, 0.62),
        ("Caderno universitário 10 matérias", 21.90, 0.66), ("Pasta suspensa, caixa com 25", 54.50, 0.70),
        ("Etiqueta adesiva 100x50, rolo", 13.10, 0.58),
    ],
    "Limpeza": [
        ("Detergente neutro 5 litros", 17.25, 0.64), ("Desinfetante 5 litros", 19.80, 0.63),
        ("Papel toalha interfolha, fardo", 68.00, 0.74), ("Saco de lixo 100 litros, pacote com 100", 44.90, 0.71),
        ("Luva nitrílica, caixa com 100", 42.70, 0.69),
    ],
    "Embalagens": [
        ("Caixa de papelão 40x30x30, pacote com 25", 158.75, 0.76), ("Fita adesiva transparente, pacote com 6", 31.40, 0.65),
        ("Plástico bolha, rolo 50 m", 79.00, 0.72), ("Envelope de segurança, pacote com 250", 92.00, 0.70),
    ],
    "Informática": [
        ("Toner compatível preto", 89.90, 0.60), ("Mouse sem fio", 46.00, 0.67), ("Teclado USB", 62.50, 0.68),
        ("Cabo HDMI 2 m", 24.90, 0.55), ("Pen drive 64 GB", 39.90, 0.73),
    ],
    "Copa e cozinha": [
        ("Café torrado e moído 500 g, caixa com 10", 189.00, 0.80), ("Copo descartável 200 ml, caixa com 2.500", 128.00, 0.77),
        ("Açúcar refinado 1 kg, fardo com 10", 47.50, 0.83), ("Guardanapo, pacote com 1.000", 22.80, 0.68),
    ],
}
PESO_CATEGORIA = {"Papelaria": 26, "Limpeza": 24, "Embalagens": 18, "Informática": 14, "Copa e cozinha": 18}
VENDEDORES = [("Ana Ribeiro", 24), ("Bruno Teixeira", 20), ("Carla Menezes", 18), ("Diego Farias", 15), ("Elaine Prado", 13), ("Fábio Nunes", 10)]
CIDADES = [("Porto Alegre", "RS", 22), ("Caxias do Sul", "RS", 16), ("Pelotas", "RS", 9), ("Florianópolis", "SC", 14),
           ("Joinville", "SC", 13), ("Blumenau", "SC", 8), ("Curitiba", "PR", 12), ("Londrina", "PR", 6)]
TIPOS = ["Padaria", "Mercado", "Clínica", "Escola", "Oficina", "Hotel", "Gráfica", "Farmácia", "Restaurante", "Escritório", "Academia", "Pet shop"]
NOMES = ["Bom Trigo", "Boa Compra", "Vida Plena", "Pequeno Sábio", "Dois Irmãos", "Estrada Real", "Ponto Final", "Bem Estar",
         "Sabor da Serra", "Central", "Corpo Ativo", "Amigo Fiel", "Jardim das Flores", "Novo Horizonte", "Santa Clara",
         "Vale Verde", "Beira Rio", "Primavera", "Alvorada", "Bela Vista"]
# sazonalidade por mês (janeiro = 1): volta às aulas em fevereiro e março, pico em novembro e dezembro
SAZONALIDADE = {1: 0.82, 2: 1.05, 3: 1.10, 4: 0.96, 5: 0.98, 6: 0.94, 7: 0.90, 8: 1.02, 9: 1.04, 10: 1.08, 11: 1.20, 12: 1.28}


def gerar(destino: Path, semente: int = 2026) -> int:
    sorteio = random.Random(semente)

    clientes = []
    usados = set()
    while len(clientes) < 64:
        nome = f"{sorteio.choice(TIPOS)} {sorteio.choice(NOMES)}"
        if nome in usados:
            continue
        usados.add(nome)
        cidade, uf, _ = sorteio.choices(CIDADES, weights=[c[2] for c in CIDADES])[0]
        vendedor = sorteio.choices([v[0] for v in VENDEDORES], weights=[v[1] for v in VENDEDORES])[0]
        clientes.append((nome, cidade, uf, vendedor, sorteio.uniform(0.4, 2.2)))

    categorias = list(PRODUTOS)
    linhas = []
    numero_pedido = 10_000
    dia = INICIO
    while dia <= FIM:
        if dia.weekday() < 6:  # sem vendas aos domingos
            crescimento = 1.0 + 0.10 * ((dia - INICIO).days / 365)
            base = 5.2 if dia.weekday() < 5 else 2.0
            esperado = base * SAZONALIDADE[dia.month] * crescimento
            pedidos = max(0, round(sorteio.gauss(esperado, esperado * 0.28)))
            for _ in range(pedidos):
                numero_pedido += 1
                nome, cidade, uf, vendedor, porte = sorteio.choices(clientes, weights=[c[4] for c in clientes])[0]
                for categoria in sorteio.sample(categorias, k=sorteio.choices([1, 2, 3, 4], weights=[38, 34, 20, 8])[0]):
                    if sorteio.random() > PESO_CATEGORIA[categoria] / 22:
                        continue
                    produto, preco, fracao_custo = sorteio.choice(PRODUTOS[categoria])
                    quantidade = max(1, round(sorteio.lognormvariate(0.9, 0.7) * porte))
                    desconto = sorteio.choice([0, 0, 0, 0.03, 0.05, 0.08])
                    valor = round(quantidade * preco * (1 - desconto), 2)
                    custo = round(quantidade * preco * fracao_custo * sorteio.uniform(0.97, 1.04), 2)
                    linhas.append((dia, f"PV-{numero_pedido}", nome, cidade, uf, vendedor, categoria, produto, quantidade, valor, custo))
        dia += timedelta(days=1)

    livro = Workbook()
    aba = livro.active
    aba.title = "Vendas"
    cabecalho = ["Data", "Pedido", "Cliente", "Cidade", "UF", "Vendedor", "Categoria", "Produto", "Quantidade", "Valor", "Custo"]
    aba.append(cabecalho)
    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", start_color="1F4E78")
    for linha in linhas:
        aba.append(list(linha))
    for indice in range(2, aba.max_row + 1):
        aba.cell(row=indice, column=1).number_format = "DD/MM/YYYY"
        aba.cell(row=indice, column=10).number_format = "#,##0.00"
        aba.cell(row=indice, column=11).number_format = "#,##0.00"
    for letra, largura in zip("ABCDEFGHIJK", (12, 11, 30, 16, 5, 18, 16, 44, 11, 13, 13)):
        aba.column_dimensions[letra].width = largura
    aba.freeze_panes = "A2"
    aba.auto_filter.ref = aba.dimensions
    destino.parent.mkdir(parents=True, exist_ok=True)
    livro.save(destino)
    return len(linhas)


if __name__ == "__main__":
    alvo = Path(__file__).parent / "dados" / "vendas.xlsx"
    total = gerar(alvo)
    print(f"{total} linhas gravadas em {alvo}")
