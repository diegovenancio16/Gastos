import flet as ft
import json
import os
import unicodedata
import tkinter as tk
import shutil

from tkinter import filedialog
from datetime import datetime
from collections import defaultdict
from copy import copy

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


ARQUIVO_JSON = "gastos.json"
PLANILHA = "CONTROLE MENSAL GASTOS 2026.xlsx"
EXPORT_FILE = "gastos_export.json"
PASTA_BACKUP = "backups"

FORMATO_MOEDA = 'R$ #,##0.00'


MAPA_MESES = {
    1: "JANEIRO",
    2: "FEVEREIRO",
    3: "MARÇO",
    4: "ABRIL",
    5: "MAIO",
    6: "JUNHO",
    7: "JULHO",
    8: "AGOSTO",
    9: "SETEMBRO",
    10: "OUTUBRO",
    11: "NOVEMBRO",
    12: "DEZEMBRO",
}


GRUPOS = [
    "RECEITAS",
    "DESPESAS FIXAS",
    "DESPESAS VARIÁVEIS",
    "DESPESAS EXTRAS",
    "BALANÇO",
]


CATEGORIA_MAPA = {
    "salario": "RECEITAS",
    "hora extra": "RECEITAS",
    "ferias": "RECEITAS",

    "financiamento": "DESPESAS FIXAS",
    "construtora": "DESPESAS FIXAS",
    "cpfl": "DESPESAS FIXAS",
    "cartao": "DESPESAS FIXAS",
    "chip": "DESPESAS FIXAS",
    "pilates": "DESPESAS FIXAS",
    "academia": "DESPESAS FIXAS",
    "mei": "DESPESAS FIXAS",
    "combustivel": "DESPESAS FIXAS",
    "pedagio": "DESPESAS FIXAS",
    "hope": "DESPESAS FIXAS",

    "mercado": "DESPESAS VARIÁVEIS",
    "farmacia": "DESPESAS VARIÁVEIS",
    "estetica": "DESPESAS VARIÁVEIS",
    "delivery": "DESPESAS VARIÁVEIS",
    "jogos": "DESPESAS VARIÁVEIS",

    "ipva": "DESPESAS EXTRAS",
    "costureira": "DESPESAS EXTRAS",
    "geladeira": "DESPESAS EXTRAS",
    "fogao": "DESPESAS EXTRAS",
    "cadeira": "DESPESAS EXTRAS",
    "pc": "DESPESAS EXTRAS",
    "moveis": "DESPESAS EXTRAS",
    "eletrodomestico": "DESPESAS EXTRAS",
}


def normalizar(texto):
    texto = str(texto).lower().strip()
    texto = unicodedata.normalize("NFD", texto)
    return "".join(c for c in texto if unicodedata.category(c) != "Mn")


def moeda(valor):
    return f"{valor:.2f}".replace(".", ",")


def sugerir_grupo(categoria):
    categoria_normalizada = normalizar(categoria)

    for chave, grupo in CATEGORIA_MAPA.items():
        if chave in categoria_normalizada:
            return grupo

    return ""


def criar_backup_planilha():
    if not os.path.exists(PLANILHA):
        return None

    if not os.path.exists(PASTA_BACKUP):
        os.makedirs(PASTA_BACKUP)

    agora = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    nome_base, extensao = os.path.splitext(
        os.path.basename(PLANILHA)
    )

    nome_backup = f"{nome_base}_backup_{agora}{extensao}"

    caminho_backup = os.path.join(
        PASTA_BACKUP,
        nome_backup
    )

    shutil.copy2(
        PLANILHA,
        caminho_backup
    )

    return caminho_backup


def obter_mes_pela_data_gasto(data_texto):
    try:
        data_parte = str(data_texto).split(" ")[0]
        data_obj = datetime.strptime(data_parte, "%d/%m/%Y")
        return data_obj.month
    except:
        return datetime.now().month


def obter_aba_do_gasto(wb, gasto):
    mes_gasto = obter_mes_pela_data_gasto(
        gasto.get("data", "")
    )

    nome_aba = MAPA_MESES.get(mes_gasto)

    if nome_aba in wb.sheetnames:
        return wb[nome_aba]

    return None


def carregar():
    if not os.path.exists(ARQUIVO_JSON):
        return []

    with open(ARQUIVO_JSON, "r", encoding="utf8") as f:
        dados = json.load(f)

    for g in dados:
        g.setdefault("detalhe", "")
        g.setdefault("processado", False)
        g.setdefault("grupo", "")

    return dados


def salvar(dados):
    with open(ARQUIVO_JSON, "w", encoding="utf8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=4)


def desmesclar_linha(aba, linha):
    intervalos = list(aba.merged_cells.ranges)

    for intervalo in intervalos:
        if intervalo.min_row <= linha <= intervalo.max_row:
            aba.unmerge_cells(str(intervalo))


def mover_mesclagens_para_baixo(aba, linha_insercao):
    mesclagens = list(aba.merged_cells.ranges)

    for intervalo in mesclagens:
        if intervalo.min_row >= linha_insercao:
            aba.unmerge_cells(str(intervalo))

    aba.insert_rows(linha_insercao)

    for intervalo in mesclagens:
        min_col = intervalo.min_col
        max_col = intervalo.max_col
        min_row = intervalo.min_row
        max_row = intervalo.max_row

        if min_row >= linha_insercao:
            min_row += 1
            max_row += 1

        inicio = f"{get_column_letter(min_col)}{min_row}"
        fim = f"{get_column_letter(max_col)}{max_row}"

        aba.merge_cells(f"{inicio}:{fim}")


def localizar_linha_categoria(aba, categoria):
    categoria_normalizada = normalizar(categoria)

    for row in aba.iter_rows():
        for cel in row:
            if isinstance(cel, MergedCell):
                continue

            if cel.value and normalizar(cel.value) == categoria_normalizada:
                return cel.row

    return None


def localizar_linha_grupo(aba, grupo):
    grupo_normalizado = normalizar(grupo)

    for row in aba.iter_rows():
        for cel in row:
            if isinstance(cel, MergedCell):
                continue

            if cel.value and normalizar(cel.value) == grupo_normalizado:
                return cel.row

    return None


def localizar_total_do_grupo(aba, linha_grupo):
    for linha in range(linha_grupo + 1, aba.max_row + 1):
        valor = aba[f"A{linha}"].value

        if valor and normalizar(valor) == "total":
            return linha

    return None


def descobrir_grupo_da_linha(aba, linha_categoria):
    grupo_atual = ""

    grupos_normalizados = [
        normalizar(g)
        for g in GRUPOS
    ]

    for linha in range(1, linha_categoria + 1):
        valor = aba[f"A{linha}"].value

        if valor and normalizar(valor) in grupos_normalizados:
            grupo_atual = str(valor).strip()

    return grupo_atual


def copiar_estilo_linha(aba, origem, destino):
    aba.row_dimensions[destino].height = aba.row_dimensions[origem].height

    for col in range(1, aba.max_column + 1):
        origem_cel = aba.cell(row=origem, column=col)
        destino_cel = aba.cell(row=destino, column=col)

        if origem_cel.has_style:
            destino_cel._style = copy(origem_cel._style)

        destino_cel.font = copy(origem_cel.font)
        destino_cel.fill = copy(origem_cel.fill)
        destino_cel.border = copy(origem_cel.border)
        destino_cel.alignment = copy(origem_cel.alignment)
        destino_cel.number_format = origem_cel.number_format


def encontrar_linhas_categorias_do_grupo(aba, linha_grupo, linha_total, grupo):
    inicio = linha_grupo + 1

    if grupo != "RECEITAS":
        if normalizar(aba[f"A{inicio}"].value) == "categoria":
            inicio += 1

    linhas = []

    for linha in range(inicio, linha_total):
        valor = aba[f"A{linha}"].value

        if valor and normalizar(valor) != "total":
            linhas.append(linha)

    return linhas


def aplicar_cor_alternada(aba, linha_nova, linha_grupo, linha_total, grupo):
    linhas_existentes = encontrar_linhas_categorias_do_grupo(
        aba,
        linha_grupo,
        linha_total,
        grupo
    )

    if len(linhas_existentes) < 2:
        return

    quantidade_antes_da_nova = len(linhas_existentes)

    if quantidade_antes_da_nova % 2 == 0:
        linha_modelo_cor = linhas_existentes[0]
    else:
        linha_modelo_cor = linhas_existentes[1]

    for col in range(1, aba.max_column + 1):
        aba.cell(row=linha_nova, column=col).fill = copy(
            aba.cell(row=linha_modelo_cor, column=col).fill
        )


def aplicar_formato_moeda(aba, linha, grupo):
    if grupo == "RECEITAS":
        aba[f"B{linha}"].number_format = FORMATO_MOEDA
    else:
        aba[f"B{linha}"].number_format = FORMATO_MOEDA
        aba[f"C{linha}"].number_format = FORMATO_MOEDA


def atualizar_formula_total(aba, grupo, linha_grupo, linha_total):
    desmesclar_linha(aba, linha_total)

    inicio = linha_grupo + 1

    if grupo != "RECEITAS":
        if normalizar(aba[f"A{inicio}"].value) == "categoria":
            inicio += 1

        fim = linha_total - 1

        aba[f"A{linha_total}"] = "TOTAL"
        aba[f"B{linha_total}"] = f"=SUM(C{inicio}:C{fim})"
        aba[f"C{linha_total}"] = None
        aba[f"B{linha_total}"].number_format = FORMATO_MOEDA
        aba[f"C{linha_total}"].number_format = FORMATO_MOEDA

    else:
        fim = linha_total - 1

        aba[f"A{linha_total}"] = "TOTAL"
        aba[f"B{linha_total}"] = f"=SUM(B{inicio}:B{fim})"
        aba[f"C{linha_total}"] = None
        aba[f"B{linha_total}"].number_format = FORMATO_MOEDA


def criar_categoria_na_planilha(aba, categoria, grupo):
    linha_grupo = localizar_linha_grupo(aba, grupo)

    if not linha_grupo:
        return None

    linha_total = localizar_total_do_grupo(aba, linha_grupo)

    if not linha_total:
        return None

    linha_modelo = linha_total - 1

    mover_mesclagens_para_baixo(
        aba,
        linha_total
    )

    linha_nova = linha_total
    linha_total_nova = linha_total + 1

    copiar_estilo_linha(
        aba,
        linha_modelo,
        linha_nova
    )

    aplicar_cor_alternada(
        aba,
        linha_nova,
        linha_grupo,
        linha_total,
        grupo
    )

    desmesclar_linha(aba, linha_nova)

    aba[f"A{linha_nova}"] = categoria.title()

    if grupo == "RECEITAS":
        aba[f"B{linha_nova}"] = 0
        aba[f"C{linha_nova}"] = None
    else:
        aba[f"B{linha_nova}"] = 0
        aba[f"C{linha_nova}"] = 0

    aplicar_formato_moeda(
        aba,
        linha_nova,
        grupo
    )

    atualizar_formula_total(
        aba,
        grupo,
        linha_grupo,
        linha_total_nova
    )

    return linha_nova


def atualizar_todos_totais(aba):
    linhas_totais = {}

    for grupo in [
        "RECEITAS",
        "DESPESAS FIXAS",
        "DESPESAS VARIÁVEIS",
        "DESPESAS EXTRAS",
    ]:
        linha_grupo = localizar_linha_grupo(aba, grupo)

        if not linha_grupo:
            continue

        linha_total = localizar_total_do_grupo(aba, linha_grupo)

        if not linha_total:
            continue

        atualizar_formula_total(
            aba,
            grupo,
            linha_grupo,
            linha_total
        )

        linhas_totais[grupo] = linha_total

    linha_balanco = localizar_linha_grupo(aba, "BALANÇO")

    if linha_balanco:
        for linha in range(linha_balanco + 1, aba.max_row + 1):
            nome = aba[f"A{linha}"].value

            if not nome:
                continue

            nome_normalizado = normalizar(nome)

            desmesclar_linha(aba, linha)

            if nome_normalizado == "total receita":
                if "RECEITAS" in linhas_totais:
                    aba[f"B{linha}"] = f"=B{linhas_totais['RECEITAS']}"
                    aba[f"C{linha}"] = None
                    aba[f"B{linha}"].number_format = FORMATO_MOEDA

            elif nome_normalizado == "total gasto":
                partes = []

                for grupo in [
                    "DESPESAS FIXAS",
                    "DESPESAS VARIÁVEIS",
                    "DESPESAS EXTRAS",
                ]:
                    if grupo in linhas_totais:
                        partes.append(f"B{linhas_totais[grupo]}")

                if partes:
                    aba[f"B{linha}"] = "=" + "+".join(partes)
                    aba[f"C{linha}"] = None
                    aba[f"B{linha}"].number_format = FORMATO_MOEDA

            elif nome_normalizado == "total guardado":
                linha_receita = None
                linha_gasto = None

                for l in range(linha_balanco + 1, aba.max_row + 1):
                    if normalizar(aba[f"A{l}"].value) == "total receita":
                        linha_receita = l

                    if normalizar(aba[f"A{l}"].value) == "total gasto":
                        linha_gasto = l

                if linha_receita and linha_gasto:
                    aba[f"B{linha}"] = f"=B{linha_receita}-B{linha_gasto}"
                    aba[f"C{linha}"] = None
                    aba[f"B{linha}"].number_format = FORMATO_MOEDA


def main(page: ft.Page):

    page.title = "Controle de Gastos"
    page.window_width = 560
    page.window_height = 950
    page.scroll = "auto"

    gastos = carregar()
    filtro = "todos"

    tela = ft.Column(expand=True)
    historico = ft.Column()
    stats = ft.Column()
    dashboard = ft.Row(wrap=True)

    categoria = ft.TextField(label="Categoria")
    valor = ft.TextField(label="Valor")
    detalhe = ft.TextField(label="Detalhamento")
    data_manual = ft.TextField(label="Data", hint_text="27/05/2026")
    hora_manual = ft.TextField(label="Hora", hint_text="14:30")

    grupo_novo = ft.Dropdown(
        label="Grupo para categoria nova",
        options=[
            ft.dropdown.Option("RECEITAS"),
            ft.dropdown.Option("DESPESAS FIXAS"),
            ft.dropdown.Option("DESPESAS VARIÁVEIS"),
            ft.dropdown.Option("DESPESAS EXTRAS"),
        ],
    )

    filtro_data = ft.TextField(label="Filtrar data", hint_text="27/05/2026")

    def card(titulo, valor_txt):
        return ft.Container(
            width=120,
            padding=15,
            border_radius=20,
            bgcolor=ft.Colors.BLUE_GREY_800,
            content=ft.Column(
                [
                    ft.Text(titulo, color=ft.Colors.WHITE70),
                    ft.Text(
                        valor_txt,
                        size=22,
                        weight=ft.FontWeight.BOLD,
                        color=ft.Colors.WHITE,
                    ),
                ]
            ),
        )

    def atualizar_dashboard():
        total = sum(g["valor"] for g in gastos)
        enviados = sum(1 for g in gastos if g.get("processado"))
        pendentes = len(gastos) - enviados

        dashboard.controls = [
            card("Total", f"R$ {moeda(total)}"),
            card("Pendentes", str(pendentes)),
            card("Enviados", str(enviados)),
            card("Gastos", str(len(gastos))),
        ]

    def mudar_filtro(novo_filtro):
        def interno(e):
            nonlocal filtro
            filtro = novo_filtro
            atualizar_tudo()

        return interno

    def limpar_campos():
        categoria.value = ""
        valor.value = ""
        detalhe.value = ""
        data_manual.value = ""
        hora_manual.value = ""
        grupo_novo.value = None

    def adicionar(e):
        try:
            valor_float = float(
                valor.value
                .replace(".", "")
                .replace(",", ".")
            )
        except:
            return

        data = data_manual.value.strip() or datetime.now().strftime("%d/%m/%Y")
        hora = hora_manual.value.strip() or datetime.now().strftime("%H:%M")

        categoria_digitada = categoria.value.strip()
        grupo_escolhido = grupo_novo.value or sugerir_grupo(categoria_digitada)

        gastos.append(
            {
                "categoria": categoria_digitada,
                "valor": valor_float,
                "detalhe": detalhe.value.strip(),
                "data": f"{data} {hora}",
                "processado": False,
                "grupo": grupo_escolhido,
            }
        )

        salvar(gastos)
        limpar_campos()
        atualizar_tudo()

    def atualizar_planilha(e):
        criar_backup_planilha()

        wb = load_workbook(PLANILHA)

        abas_atualizadas = set()

        for g in gastos:
            if g.get("processado", False):
                continue

            aba = obter_aba_do_gasto(
                wb,
                g
            )

            if aba is None:
                continue

            linha_categoria = localizar_linha_categoria(
                aba,
                g["categoria"]
            )

            grupo = g.get("grupo", "")

            if not linha_categoria:
                if not grupo:
                    continue

                linha_categoria = criar_categoria_na_planilha(
                    aba,
                    g["categoria"],
                    grupo
                )

                if not linha_categoria:
                    continue

            grupo_real = descobrir_grupo_da_linha(
                aba,
                linha_categoria
            )

            if normalizar(grupo_real) == normalizar("RECEITAS"):
                celula_valor = f"B{linha_categoria}"
            else:
                celula_valor = f"C{linha_categoria}"

            desmesclar_linha(aba, linha_categoria)

            valor_atual = aba[celula_valor].value or 0

            try:
                valor_atual = float(valor_atual)
            except:
                valor_atual = 0

            aba[celula_valor] = valor_atual + g["valor"]
            aba[celula_valor].number_format = FORMATO_MOEDA

            comentario_atual = ""

            if aba[celula_valor].comment:
                comentario_atual = aba[celula_valor].comment.text

            novo_comentario = (
                f"{g['data'][:5]} "
                f"R$ {moeda(g['valor'])} "
                f"{g.get('detalhe', '')}"
            ).strip()

            if comentario_atual:
                comentario_atual += "\n"

            comentario_atual += novo_comentario

            aba[celula_valor].comment = Comment(
                comentario_atual,
                "Sistema"
            )

            g["processado"] = True
            abas_atualizadas.add(aba.title)

        for nome_aba in abas_atualizadas:
            atualizar_todos_totais(
                wb[nome_aba]
            )

        wb.save(PLANILHA)
        salvar(gastos)
        atualizar_tudo()

    def exportar(e):
        with open(EXPORT_FILE, "w", encoding="utf8") as f:
            json.dump(gastos, f, ensure_ascii=False, indent=4)

    def importar(e):
        root = tk.Tk()
        root.withdraw()

        arquivo = filedialog.askopenfilename(
            filetypes=[("json", "*.json")]
        )

        root.destroy()

        if not arquivo:
            return

        with open(arquivo, "r", encoding="utf8") as f:
            novos = json.load(f)

        existentes = {
            (
                x.get("categoria", ""),
                x.get("valor", 0),
                x.get("data", ""),
            )
            for x in gastos
        }

        for n in novos:
            n.setdefault("detalhe", "")
            n.setdefault("processado", False)
            n.setdefault("grupo", "")

            chave = (
                n.get("categoria", ""),
                n.get("valor", 0),
                n.get("data", ""),
            )

            if chave not in existentes:
                gastos.append(n)

        salvar(gastos)
        atualizar_tudo()

    def excluir(indice):
        def interno(e):
            gastos.pop(indice)
            salvar(gastos)
            atualizar_tudo()

        return interno

    def editar(indice):
        def interno(e):
            g = gastos[indice]

            categoria.value = g.get("categoria", "")
            valor.value = str(g.get("valor", ""))
            detalhe.value = g.get("detalhe", "")
            grupo_novo.value = g.get("grupo", None)

            if " " in g.get("data", ""):
                data, hora = g["data"].split(" ", 1)
                data_manual.value = data
                hora_manual.value = hora

            gastos.pop(indice)
            salvar(gastos)
            atualizar_tudo()

            page.navigation_bar.selected_index = 0
            mostrar_tela(0)

        return interno

    def atualizar_historico():
        historico.controls.clear()

        for indice, g in reversed(list(enumerate(gastos))):
            if filtro == "pendente" and g.get("processado", False):
                continue

            if filtro == "enviado" and not g.get("processado", False):
                continue

            if filtro_data.value:
                if not g["data"].startswith(filtro_data.value):
                    continue

            status = "✓" if g.get("processado", False) else "•"

            historico.controls.append(
                ft.Card(
                    content=ft.Container(
                        padding=15,
                        content=ft.Column(
                            [
                                ft.Text(
                                    f"{status} {g.get('categoria', '')}",
                                    size=18,
                                ),
                                ft.Text(f"Grupo: {g.get('grupo', '')}"),
                                ft.Text(f"R$ {moeda(g.get('valor', 0))}"),
                                ft.Text(g.get("detalhe", "")),
                                ft.Text(g.get("data", "")),
                                ft.Row(
                                    [
                                        ft.IconButton(
                                            icon=ft.Icons.EDIT,
                                            on_click=editar(indice),
                                        ),
                                        ft.IconButton(
                                            icon=ft.Icons.DELETE,
                                            on_click=excluir(indice),
                                        ),
                                    ]
                                ),
                            ]
                        ),
                    )
                )
            )

    def atualizar_stats():
        stats.controls.clear()

        por_grupo = defaultdict(float)
        por_categoria = defaultdict(float)

        for g in gastos:
            por_grupo[g.get("grupo", "SEM GRUPO")] += g.get("valor", 0)
            por_categoria[g.get("categoria", "")] += g.get("valor", 0)

        stats.controls.append(
            ft.Text("Por grupo", size=24, weight=ft.FontWeight.BOLD)
        )

        for grupo, total in sorted(por_grupo.items()):
            stats.controls.append(
                ft.Card(
                    content=ft.Container(
                        padding=10,
                        content=ft.Row(
                            [
                                ft.Text(grupo, expand=True),
                                ft.Text(f"R$ {moeda(total)}"),
                            ]
                        ),
                    )
                )
            )

        stats.controls.append(
            ft.Text("Por categoria", size=24, weight=ft.FontWeight.BOLD)
        )

        for cat, total in sorted(por_categoria.items()):
            stats.controls.append(
                ft.Card(
                    content=ft.Container(
                        padding=10,
                        content=ft.Row(
                            [
                                ft.Text(cat, expand=True),
                                ft.Text(f"R$ {moeda(total)}"),
                            ]
                        ),
                    )
                )
            )

    def atualizar_tudo():
        atualizar_dashboard()
        atualizar_historico()
        atualizar_stats()
        page.update()

    def mostrar_tela(indice):
        tela.controls.clear()

        if indice == 0:
            tela.controls = [
                dashboard,
                categoria,
                valor,
                detalhe,
                data_manual,
                hora_manual,
                grupo_novo,
                ft.ElevatedButton(
                    "Adicionar",
                    on_click=adicionar,
                ),
                ft.ElevatedButton(
                    "Atualizar Planilha",
                    on_click=atualizar_planilha,
                ),
                ft.Row(
                    [
                        ft.ElevatedButton(
                            "Exportar",
                            on_click=exportar,
                        ),
                        ft.ElevatedButton(
                            "Importar",
                            on_click=importar,
                        ),
                    ]
                ),
            ]

        elif indice == 1:
            tela.controls = [
                dashboard,
                ft.Row(
                    [
                        ft.ElevatedButton(
                            "Todos",
                            on_click=mudar_filtro("todos"),
                        ),
                        ft.ElevatedButton(
                            "Pendentes",
                            on_click=mudar_filtro("pendente"),
                        ),
                        ft.ElevatedButton(
                            "Enviados",
                            on_click=mudar_filtro("enviado"),
                        ),
                    ],
                    wrap=True,
                ),
                filtro_data,
                ft.ElevatedButton(
                    "Filtrar",
                    on_click=lambda e: atualizar_tudo(),
                ),
                historico,
            ]

        else:
            tela.controls = [
                dashboard,
                stats,
            ]

        page.update()

    def navegar(e):
        mostrar_tela(e.control.selected_index)

    page.add(tela)

    page.navigation_bar = ft.NavigationBar(
        selected_index=0,
        on_change=navegar,
        destinations=[
            ft.NavigationBarDestination(
                icon=ft.Icons.ADD,
                label="Adicionar",
            ),
            ft.NavigationBarDestination(
                icon=ft.Icons.LIST,
                label="Histórico",
            ),
            ft.NavigationBarDestination(
                icon=ft.Icons.BAR_CHART,
                label="Stats",
            ),
        ],
    )

    mostrar_tela(0)
    atualizar_tudo()


ft.app(target=main)