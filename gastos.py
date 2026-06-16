from openpyxl import load_workbook
from datetime import datetime
import re

ARQUIVO = "CONTROLE MENSAL GASTOS 2026.xlsx"


MAPA_MESES = {
    1:"JANEIRO",
    2:"FEVEREIRO",
    3:"MARÇO",
    4:"ABRIL",
    5:"MAIO",
    6:"JUNHO",
    7:"JULHO",
    8:"AGOSTO",
    9:"SETEMBRO",
    10:"OUTUBRO",
    11:"NOVEMBRO",
    12:"DEZEMBRO"
}


def interpretar(texto):

    texto = texto.lower().strip()

    match = re.match(
        r"(.+?)\s+([\d,\.]+)$",
        texto
    )

    if not match:

        raise Exception(
            "Formato inválido. Use: categoria valor"
        )

    categoria = match.group(1).strip()

    valor = float(
        match.group(2)
        .replace(".","")
        .replace(",",".")
    )

    return categoria, valor


def atualizar_planilha(
        categoria,
        valor
):

    wb = load_workbook(
        ARQUIVO
    )

    mes = MAPA_MESES[
        datetime.now().month
    ]

    aba = wb[mes]

    encontrou = False

    for linha in aba.iter_rows():

        for celula in linha:

            if celula.value:

                texto = str(
                    celula.value
                ).lower().strip()

                if texto == categoria:

                    linha_excel = celula.row

                    # ALTERE ESTA COLUNA SE NECESSÁRIO
                    coluna_valor_real = "C"

                    celula_valor = (
                        f"{coluna_valor_real}"
                        f"{linha_excel}"
                    )

                    valor_atual = (
                        aba[
                            celula_valor
                        ].value
                        or 0
                    )

                    try:

                        valor_atual = float(
                            valor_atual
                        )

                    except:

                        valor_atual = 0

                    aba[
                        celula_valor
                    ] = (
                        valor_atual
                        + valor
                    )

                    encontrou = True

                    print(
                        f"\n✅ {categoria} atualizado!"
                    )

                    print(
                        f"Valor adicionado: R$ {valor}"
                    )

                    break

        if encontrou:

            break


    if not encontrou:

        print(
            "\n❌ Categoria não encontrada."
        )


    wb.save(
        ARQUIVO
    )


if __name__ == "__main__":

    entrada = input(
        "\nDigite gasto: "
    )

    categoria, valor = interpretar(
        entrada
    )

    atualizar_planilha(
        categoria,
        valor
    )