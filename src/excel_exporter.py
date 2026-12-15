from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import (
    BarChart,
    DoughnutChart,
    Reference,
)
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import (
    Alignment,
    Font,
    PatternFill,
)
from openpyxl.utils import get_column_letter
from .comparison_rules import (
    get_comparison_fields,
    get_review_fields,
)
from .comparator import (
    NUMERIC_FIELDS,
    build_icms_groups,
    compare_matched_records,
)
from .matcher import (
    analyze_all_records,
    load_daily_cigam_records,
    load_period_cigam_records,
    load_relevant_base_records,
)


PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
OUTPUT_FILE = OUTPUT_DIR / "Fiscal_Comparison.xlsx"

# ============================================================
# para utilizar peiodo predeterminado comentar o daily e utilizar o monthly, depois ajustar as datas
# ============================================================
REPORT_MODE = "DAILY"
# REPORT_MODE = "MONTHLY"
# REPORT_START_DATE = date(2026, 12, 11)
# REPORT_END_DATE = date(2026, 12, 14)

INTEGER_NUMERIC_FORMAT = "0"
DECIMAL_NUMERIC_FORMAT = "0.###############################"

HEADER_FILL = PatternFill(
    fill_type="solid",
    fgColor="1F4E78",
)

HEADER_FONT = Font(
    color="FFFFFF",
    bold=True,
)

RED_FILL = PatternFill(
    fill_type="solid",
    fgColor="FFC7CE",
)

YELLOW_FILL = PatternFill(
    fill_type="solid",
    fgColor="FFF2CC",
)

GREEN_FILL = PatternFill(
    fill_type="solid",
    fgColor="C6EFCE",
)

ORANGE_FILL = PatternFill(
    fill_type="solid",
    fgColor="FCE4D6",
)

LOW_CONFIDENCE_FILL = PatternFill(
    fill_type="solid",
    fgColor="F4B183",
)

GRAY_FILL = PatternFill(
    fill_type="solid",
    fgColor="D9E1F2",
)

DASHBOARD_BLUE_FILL = PatternFill(
    fill_type="solid",
    fgColor="5B9BD5",
)

DASHBOARD_DARK_BLUE_FILL = PatternFill(
    fill_type="solid",
    fgColor="1F4E78",
)

DASHBOARD_RED_FILL = PatternFill(
    fill_type="solid",
    fgColor="C00000",
)

DASHBOARD_YELLOW_FILL = PatternFill(
    fill_type="solid",
    fgColor="BF9000",
)

DASHBOARD_GREEN_FILL = PatternFill(
    fill_type="solid",
    fgColor="548235",
)

DASHBOARD_ORANGE_FILL = PatternFill(
    fill_type="solid",
    fgColor="C65911",
)

DASHBOARD_GRAY_FILL = PatternFill(
    fill_type="solid",
    fgColor="7F7F7F",
)

DASHBOARD_WHITE_FONT = Font(
    color="FFFFFF",
    bold=True,
)

DASHBOARD_VALUE_FONT = Font(
    color="FFFFFF",
    bold=True,
    size=20,
)

DASHBOARD_LABEL_FONT = Font(
    color="FFFFFF",
    bold=True,
    size=10,
)

METADATA_COLUMNS = [
    "COMPARISON_STATUS",
    "MATCH_STATUS",
    "MATCH_CONFIDENCE",
    "BASE_ROW",
    "CIGAM_ROW",
    "CD_UNI_NEG",
    "NF",
    "CNPJ_CPF",
    "DATA_EMISSAO",
    "CHAVE_ITEM",
    "DIFFERENCE_COUNT",
    "REVIEW_DIFFERENCE_COUNT",
    "DIFFERENT_FIELDS",
    "REVIEW_FIELDS",
]

KEY_OUTPUT_FIELDS = [
    "CD_UNI_NEG",
    "NF",
    "CNPJ_CPF",
    "DATA_EMISSAO",
    "CD_CLASS_FISCAL",
    "QTD_ENTRADA",
    "VLR_ENTRADA",
]

TEXT_IDENTIFIER_FIELDS = {
    "CD_UNI_NEG",
    "NF",
    "CNPJ_CPF",
    "CHAVE_ITEM",
    "CD_CLASS_FISCAL",
    "CTS_ICMS",
    "CTS_PIS",
    "CTS_COFINS",
    "CTS_IPI",
}


TEXT_IDENTIFIER_PREFIXES = (
    "BASE_",
    "CIGAM_",
)


def excel_safe_value(value):
    if isinstance(value, Decimal):
        return str(value)

    if isinstance(value, (datetime, date)):
        return value

    return value


def style_header(worksheet):
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

    worksheet.freeze_panes = "A2"
    worksheet.row_dimensions[1].height = 35

    if worksheet.max_column > 0:
        worksheet.auto_filter.ref = worksheet.dimensions


def adjust_column_widths(
    worksheet,
    maximum_width=35,
):

    for column_cells in worksheet.columns:

        column_index = column_cells[0].column
        column_letter = get_column_letter(column_index)

        maximum_length = 0

        for cell in column_cells:

            value = cell.value

            if value is None:
                continue

            value_length = len(str(value))

            if value_length > maximum_length:
                maximum_length = value_length

        adjusted_width = min(
            maximum_length + 2,
            maximum_width,
        )

        worksheet.column_dimensions[
            column_letter
        ].width = max(adjusted_width, 12)

def format_date_columns(worksheet):
    for column_number in range(
        1,
        worksheet.max_column + 1,
    ):
        header = worksheet.cell(
            row=1,
            column=column_number,
        ).value

        if header != "DATA_EMISSAO":
            continue

        for row_number in range(
            2,
            worksheet.max_row + 1,
        ):
            date_cell = worksheet.cell(
                row=row_number,
                column=column_number,
            )

            if date_cell.value is not None:
                date_cell.number_format = "dd/mm/yyyy"


def get_original_field_name(header):
    if header is None:
        return ""

    header = str(header).strip()

    for prefix in TEXT_IDENTIFIER_PREFIXES:

        if header.startswith(prefix):
            return header[len(prefix):]

    return header


def convert_identifier_to_text(
    field_name,
    value,
):
    if value is None:
        return None

    text_value = str(value).strip()

    if field_name == "CNPJ_CPF":

        digits = "".join(
            character
            for character in text_value
            if character.isdigit()
        )

        if len(digits) == 14:
            return digits.zfill(14)

        if len(digits) == 11:
            return digits.zfill(11)

        return digits

    if field_name == "CD_UNI_NEG":

        if text_value.endswith(".0"):

            possible_integer = text_value[:-2]

            if possible_integer.isdigit():
                return possible_integer

        return text_value

    if field_name == "NF":

        if text_value.endswith(".0"):

            possible_integer = text_value[:-2]

            if possible_integer.isdigit():
                return possible_integer

        return text_value

    if field_name == "CD_CLASS_FISCAL":

        if text_value.endswith(".0"):

            possible_integer = text_value[:-2]

            if possible_integer.isdigit():
                return possible_integer

        return text_value

    return text_value


def format_identifier_columns(worksheet):
    for column_number in range(
        1,
        worksheet.max_column + 1,
    ):
        header = worksheet.cell(
            row=1,
            column=column_number,
        ).value

        original_field_name = get_original_field_name(
            header
        )

        if original_field_name not in TEXT_IDENTIFIER_FIELDS:
            continue

        for row_number in range(
            2,
            worksheet.max_row + 1,
        ):
            cell = worksheet.cell(
                row=row_number,
                column=column_number,
            )

            if cell.value is None:
                continue

            cell.value = convert_identifier_to_text(
                original_field_name,
                cell.value,
            )

            cell.number_format = "@"


def format_numeric_columns(worksheet):
    for column_number in range(
        1,
        worksheet.max_column + 1,
    ):
        header = worksheet.cell(
            row=1,
            column=column_number,
        ).value

        original_field_name = get_original_field_name(
            header
        )

        if original_field_name not in NUMERIC_FIELDS:
            continue

        for row_number in range(
            2,
            worksheet.max_row + 1,
        ):
            cell = worksheet.cell(
                row=row_number,
                column=column_number,
            )

            value = cell.value

            if value is None:
                continue

            if isinstance(value, bool):
                continue

            if not isinstance(
                value,
                (
                    int,
                    float,
                    Decimal,
                ),
            ):
                continue

            if isinstance(value, int):
                cell.number_format = INTEGER_NUMERIC_FORMAT
                continue

            if isinstance(value, Decimal):

                if value == value.to_integral_value():
                    cell.number_format = INTEGER_NUMERIC_FORMAT
                else:
                    cell.number_format = DECIMAL_NUMERIC_FORMAT

                continue

            if isinstance(value, float):

                if value.is_integer():
                    cell.number_format = INTEGER_NUMERIC_FORMAT
                else:
                    cell.number_format = DECIMAL_NUMERIC_FORMAT


def highlight_low_confidence_row(
    worksheet,
    row_number,
):
    red_color = RED_FILL.fgColor.rgb
    yellow_color = YELLOW_FILL.fgColor.rgb
    green_color = GREEN_FILL.fgColor.rgb

    for column_number in range(
        1,
        worksheet.max_column + 1,
    ):
        cell = worksheet.cell(
            row=row_number,
            column=column_number,
        )

        current_color = cell.fill.fgColor.rgb

        if (
            cell.fill.fill_type == "solid"
            and current_color in {
                red_color,
                yellow_color,
                green_color,
            }
        ):
            continue

        cell.fill = LOW_CONFIDENCE_FILL

def get_all_audit_fields():
    fields = (
        get_comparison_fields()
        + get_review_fields()
    )

    return list(dict.fromkeys(fields))


def build_comparison_headers():
    headers = list(METADATA_COLUMNS)

    for field_name in get_all_audit_fields():

        headers.append(
            f"BASE_{field_name}"
        )

        headers.append(
            f"CIGAM_{field_name}"
        )

    return headers


def write_comparison_header(worksheet):
    headers = build_comparison_headers()

    for column_number, header in enumerate(
        headers,
        start=1,
    ):
        worksheet.cell(
            row=1,
            column=column_number,
            value=header,
        )

    style_header(worksheet)

    return {
        header: index
        for index, header in enumerate(
            headers,
            start=1,
        )
    }


def get_fiscal_field_statuses(
    comparison: dict,
) -> dict:
    """
    Retorna o resultado fiscal de cada campo
    que possui regra específica.

    Esses resultados serão usados apenas
    para colorir as colunas existentes
    BASE_* e CIGAM_*.
    """

    return {
        "CTS_ICMS": comparison[
            "status_cst"
        ],
        "VLR_ICMS": comparison[
            "status_vlr_icms"
        ],
        "ICMS_OUTROS": comparison[
            "status_icms_outros"
        ],
        "ICMS_NAO_TRI": comparison[
            "status_icms_nao_tri"
        ],
    }


def get_fiscal_status_fill(
    status: str,
):
    """
    Define a cor do campo conforme
    o resultado da regra fiscal.
    """

    normalized_status = str(
        status or ""
    ).strip().upper()

    if normalized_status == "ERRADO":
        return RED_FILL

    if normalized_status == "REVISÃO":
        return YELLOW_FILL

    if normalized_status == "CORRETO":
        return GREEN_FILL

    return None


def write_comparison_row(
    worksheet,
    comparison,
    column_map,
):
    row_number = worksheet.max_row + 1

    different_fields = set(
        comparison["different_fields"]
    )

    review_fields = set(
        comparison["review_fields"]
    )

    fiscal_field_statuses = (
        get_fiscal_field_statuses(
            comparison
        )
    )

    metadata = {
        "COMPARISON_STATUS": comparison[
            "comparison_status"
        ],
        "MATCH_STATUS": comparison[
            "match_status"
        ],
        "MATCH_CONFIDENCE": comparison[
            "match_confidence"
        ],
        "BASE_ROW": comparison["base_row"],
        "CIGAM_ROW": comparison["cigam_row"],
        "CD_UNI_NEG": comparison[
            "business_unit"
        ],
        "NF": comparison[
            "invoice_number"
        ],
        "CNPJ_CPF": comparison["document"],
        "DATA_EMISSAO": comparison[
            "emission_date"
        ],
        "CHAVE_ITEM": comparison[
            "base_item_key"
        ],
        "DIFFERENCE_COUNT": comparison[
            "difference_count"
        ],
        "REVIEW_DIFFERENCE_COUNT": comparison[
            "review_difference_count"
        ],
        "DIFFERENT_FIELDS": ", ".join(
            comparison["different_fields"]
        ),
        "REVIEW_FIELDS": ", ".join(
            comparison["review_fields"]
        ),
    }

    for header, value in metadata.items():

        worksheet.cell(
            row=row_number,
            column=column_map[header],
            value=excel_safe_value(value),
        )

    base_record = comparison["base_record"]
    cigam_record = comparison["cigam_record"]

    for field_name in get_all_audit_fields():

        base_column = column_map[
            f"BASE_{field_name}"
        ]

        cigam_column = column_map[
            f"CIGAM_{field_name}"
        ]

        base_cell = worksheet.cell(
            row=row_number,
            column=base_column,
            value=excel_safe_value(
                base_record.get(field_name)
            ),
        )

        cigam_cell = worksheet.cell(
            row=row_number,
            column=cigam_column,
            value=excel_safe_value(
                cigam_record.get(field_name)
            ),
        )

        # Campos com regra fiscal específica utilizam
        # CORRETO / ERRADO / REVISÃO calculado no comparator.
        if field_name in fiscal_field_statuses:
            fiscal_status = (
                fiscal_field_statuses[
                    field_name
                ]
            )

            fiscal_fill = get_fiscal_status_fill(
                fiscal_status
            )

            if fiscal_fill is not None:
                base_cell.fill = fiscal_fill
                cigam_cell.fill = fiscal_fill

        # Demais campos continuam usando a regra antiga.
        elif field_name in different_fields:
            base_cell.fill = RED_FILL
            cigam_cell.fill = RED_FILL

        elif field_name in review_fields:
            base_cell.fill = YELLOW_FILL
            cigam_cell.fill = YELLOW_FILL

    status_cell = worksheet.cell(
        row=row_number,
        column=column_map[
            "COMPARISON_STATUS"
        ],
    )

    if comparison["comparison_status"] == "DIVERGENTE":
        status_cell.fill = RED_FILL

    elif comparison["comparison_status"] == "REVISAO_PENDENTE":
        status_cell.fill = YELLOW_FILL

    else:
        status_cell.fill = GREEN_FILL

    match_status_cell = worksheet.cell(
        row=row_number,
        column=column_map["MATCH_STATUS"],
    )

    if comparison["match_status"] == "MATCH_POR_ELIMINACAO":

        highlight_low_confidence_row(
            worksheet,
            row_number,
        )

        match_status_cell.fill = LOW_CONFIDENCE_FILL
        match_status_cell.font = Font(
            bold=True,
            color="9C0006",
        )


def create_comparison_sheet(
    workbook,
    sheet_name,
    comparisons,
):
    worksheet = workbook.create_sheet(
        title=sheet_name
    )

    column_map = write_comparison_header(
        worksheet
    )

    for comparison in comparisons:

        write_comparison_row(
            worksheet,
            comparison,
            column_map,
        )

    format_date_columns(
        worksheet
    )

    format_identifier_columns(
        worksheet
    )

    format_numeric_columns(
        worksheet
    )

    adjust_column_widths(
        worksheet
    )

    return worksheet


def get_status_reason(
    status,
    item,
):
    if status == "MATCH_NAO_RESOLVIDO":

        return (
            "A nota foi localizada na Base Fiscal, mas o item "
            "não apresentou uma associação segura pelas regras "
            "de matching disponíveis."
        )

    if status == "NOTA_NAO_ENCONTRADA":

        return (
            "Não foi localizada na Base Fiscal uma nota com a "
            "mesma combinação de CD_UNI_NEG, NF, CNPJ_CPF e "
            "DATA_EMISSAO."
        )

    if status == "ITEM_BASE_NAO_UTILIZADO":

        return (
            "O item existe na Base Fiscal, mas não foi utilizado "
            "em nenhuma associação com os registros do CIGAM."
        )

    return (
        "Status sem motivo específico configurado."
    )


def write_simple_records_sheet(
    workbook,
    sheet_name,
    records,
    source_name,
):
    worksheet = workbook.create_sheet(
        title=sheet_name
    )

    headers = [
        "STATUS",
        "MOTIVO_STATUS",
        "SOURCE",
        "EXCEL_ROW",
        *KEY_OUTPUT_FIELDS,
    ]

    for column_number, header in enumerate(
        headers,
        start=1,
    ):
        worksheet.cell(
            row=1,
            column=column_number,
            value=header,
        )

    style_header(
        worksheet
    )

    for item in records:

        record = item[source_name]
        status = item.get("status")

        status_reason = get_status_reason(
            status,
            item,
        )

        row = [
            status,
            status_reason,
            source_name.upper(),
            record.get("_EXCEL_ROW"),
        ]

        for field_name in KEY_OUTPUT_FIELDS:

            row.append(
                excel_safe_value(
                    record.get(field_name)
                )
            )

        worksheet.append(row)

        result_row = worksheet.max_row

        status_cell = worksheet.cell(
            row=result_row,
            column=1,
        )

        reason_cell = worksheet.cell(
            row=result_row,
            column=2,
        )

        status_cell.fill = ORANGE_FILL
        reason_cell.fill = ORANGE_FILL

        reason_cell.alignment = Alignment(
            vertical="top",
            wrap_text=True,
        )

    format_date_columns(
        worksheet
    )

    format_identifier_columns(
        worksheet
    )

    format_numeric_columns(
        worksheet
    )

    adjust_column_widths(
        worksheet
    )

    worksheet.column_dimensions["B"].width = 65

    return worksheet


def add_color_legend(worksheet):
    worksheet["E3"] = "Legenda de cores"
    worksheet["E3"].fill = HEADER_FILL
    worksheet["E3"].font = HEADER_FONT
    worksheet["E3"].alignment = Alignment(
        horizontal="center",
        vertical="center",
    )

    worksheet["F3"] = "Significado"
    worksheet["F3"].fill = HEADER_FILL
    worksheet["F3"].font = HEADER_FONT
    worksheet["F3"].alignment = Alignment(
        horizontal="center",
        vertical="center",
    )

    legend_items = [
        (
            "Vermelho",
            "Divergência confirmada",
            RED_FILL,
        ),
        (
            "Amarelo",
            "Diferença pendente de revisão fiscal",
            YELLOW_FILL,
        ),
        (
            "Laranja",
            "Match por eliminação com confiança baixa",
            LOW_CONFIDENCE_FILL,
        ),
        (
            "Verde",
            "Registro sem divergência",
            GREEN_FILL,
        ),
        (
            "Azul",
            "Cabeçalhos e títulos",
            HEADER_FILL,
        ),
    ]

    start_row = 4

    for position, legend_item in enumerate(
        legend_items,
        start=start_row,
    ):
        color_name, description, fill = legend_item

        color_cell = worksheet.cell(
            row=position,
            column=5,
            value=color_name,
        )

        description_cell = worksheet.cell(
            row=position,
            column=6,
            value=description,
        )

        color_cell.fill = fill
        color_cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

        description_cell.alignment = Alignment(
            vertical="center",
            wrap_text=True,
        )

        if color_name == "Azul":
            color_cell.font = HEADER_FONT

        elif color_name == "Laranja":
            color_cell.font = Font(
                bold=True,
                color="9C0006",
            )

    worksheet.column_dimensions["E"].width = 18
    worksheet.column_dimensions["F"].width = 48

    for row_number in range(
        start_row,
        start_row + len(legend_items),
    ):
        worksheet.row_dimensions[
            row_number
        ].height = 25


def create_summary_sheet(
    workbook,
    base_records,
    cigam_records,
    matching_results,
    comparison_results,
):
    worksheet = workbook.create_sheet(
        title="Resumo",
        index=0,
    )
    worksheet.sheet_view.showGridLines = False
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.outlinePr.summaryBelow = True

    # Cabeçalho do dashboard
    worksheet.merge_cells("A1:L1")
    worksheet["A1"] = "Resumo da Comparação Fiscal"
    worksheet["A1"].font = Font(
        name="Aptos Display",
        bold=True,
        size=20,
        color="FFFFFF",
    )
    worksheet["A1"].fill = DASHBOARD_DARK_BLUE_FILL
    worksheet["A1"].alignment = Alignment(
        horizontal="center",
        vertical="center",
    )
    for column_number in range(1, 13):
        worksheet.cell(row=1, column=column_number).fill = (
            DASHBOARD_DARK_BLUE_FILL
        )
    worksheet.row_dimensions[1].height = 38

    if REPORT_MODE == "MONTHLY":
        reference_text = (
            f"Período analisado: "
            f"{REPORT_START_DATE.strftime('%d/%m/%Y')} a "
            f"{REPORT_END_DATE.strftime('%d/%m/%Y')}"
        )
    else:
        reference_text = "Processamento diário: DATA_ENTRADA do dia anterior"

    worksheet.merge_cells("A2:L2")
    worksheet["A2"] = (
        "Visão gerencial do processamento e resultado da comparação  |  "
        f"{reference_text}"
    )
    worksheet["A2"].font = Font(
        name="Aptos",
        italic=True,
        size=10,
        color="D9EAF7",
    )
    worksheet["A2"].fill = DASHBOARD_DARK_BLUE_FILL
    worksheet["A2"].alignment = Alignment(
        horizontal="center",
        vertical="center",
    )
    for column_number in range(1, 13):
        worksheet.cell(row=2, column=column_number).fill = (
            DASHBOARD_DARK_BLUE_FILL
        )
    worksheet.row_dimensions[2].height = 24
    worksheet.row_dimensions[3].height = 8

    add_kpi_cards(
        worksheet=worksheet,
        base_records=base_records,
        cigam_records=cigam_records,
        comparison_results=comparison_results,
    )

    add_dashboard_charts(
        worksheet=worksheet,
        comparison_results=comparison_results,
    )

    add_dashboard_legend(
        worksheet=worksheet,
        start_row=28,
    )

    table_start_row = 44
    style_merged_range(
        worksheet,
        f"A{table_start_row}:F{table_start_row}",
        DASHBOARD_DARK_BLUE_FILL,
        Font(
            name="Aptos",
            bold=True,
            size=13,
            color="FFFFFF",
        ),
        horizontal="left",
    )
    worksheet.cell(
        row=table_start_row,
        column=1,
        value="Resumo detalhado",
    )
    worksheet.row_dimensions[table_start_row].height = 27

    header_row = table_start_row + 1
    headers = (
        (1, 2, "Métrica"),
        (3, 3, "Quantidade"),
        (4, 6, "Descrição"),
    )
    for start_column, end_column, label in headers:
        cell_range = (
            f"{get_column_letter(start_column)}{header_row}:"
            f"{get_column_letter(end_column)}{header_row}"
        )
        style_merged_range(
            worksheet,
            cell_range,
            HEADER_FILL,
            HEADER_FONT,
        )
        worksheet.cell(
            row=header_row,
            column=start_column,
            value=label,
        )
    worksheet.row_dimensions[header_row].height = 25

    metrics = [
        (
            "Registros da Base Fiscal",
            len(base_records),
            "Total de registros carregados da Base Fiscal",
        ),
        (
            "Registros do CIGAM",
            len(cigam_records),
            "Total de registros filtrados no NF_FISCAL_ENTRADA",
        ),
        (
            "Pares associados",
            len(comparison_results["comparisons"]),
            "Pares associados pelas regras de matching",
        ),
        (
            "Divergências confirmadas",
            len(comparison_results["divergent"]),
            "Pares com pelo menos uma divergência confirmada",
        ),
        (
            "Somente revisão",
            len(comparison_results["review_pending"]),
            "Pares com diferenças classificadas somente para revisão",
        ),
        (
            "Sem divergências",
            len(comparison_results["without_difference"]),
            "Pares sem divergências ou pendências",
        ),
        (
            "Matches não resolvidos",
            len(comparison_results["unresolved"]),
            "Itens sem associação segura",
        ),
        (
            "Notas não encontradas",
            len(comparison_results["invoice_not_found"]),
            "Linhas do CIGAM sem nota correspondente na Base Fiscal",
        ),
        (
            "Itens da Base não utilizados",
            len(comparison_results["unused_base"]),
            "Itens da Base Fiscal não utilizados no matching",
        ),
    ]

    row_number = header_row + 1
    for index, (metric_label, quantity, description) in enumerate(metrics):
        fill = PatternFill(
            fill_type="solid",
            fgColor="F3F6FA" if index % 2 == 0 else "E7EDF5",
        )
        worksheet.merge_cells(
            start_row=row_number,
            start_column=1,
            end_row=row_number,
            end_column=2,
        )
        worksheet.merge_cells(
            start_row=row_number,
            start_column=4,
            end_row=row_number,
            end_column=6,
        )
        worksheet.cell(
            row=row_number,
            column=1,
            value=metric_label,
        )
        worksheet.cell(
            row=row_number,
            column=3,
            value=quantity,
        )
        worksheet.cell(
            row=row_number,
            column=4,
            value=description,
        )
        for column_number in range(1, 7):
            cell = worksheet.cell(row=row_number, column=column_number)
            cell.fill = fill
            cell.font = Font(name="Aptos", size=10, color="1F1F1F")
            cell.alignment = Alignment(
                horizontal="right" if column_number == 3 else "left",
                vertical="center",
                wrap_text=True,
            )
        worksheet.cell(row=row_number, column=3).font = Font(
            name="Aptos",
            bold=True,
            size=10,
            color="1F1F1F",
        )
        worksheet.cell(row=row_number, column=3).number_format = "#,##0"
        worksheet.row_dimensions[row_number].height = 22
        row_number += 1

    # Tabelas por campo, lado a lado
    details_start_row = row_number + 2
    divergence_title_range = (
        f"A{details_start_row}:C{details_start_row}"
    )
    review_title_range = (
        f"E{details_start_row}:G{details_start_row}"
    )

    style_merged_range(
        worksheet,
        divergence_title_range,
        DASHBOARD_RED_FILL,
        DASHBOARD_WHITE_FONT,
        horizontal="left",
    )
    worksheet.cell(
        row=details_start_row,
        column=1,
        value="Divergências confirmadas por campo",
    )

    style_merged_range(
        worksheet,
        review_title_range,
        DASHBOARD_YELLOW_FILL,
        DASHBOARD_WHITE_FONT,
        horizontal="left",
    )
    worksheet.cell(
        row=details_start_row,
        column=5,
        value="Diferenças em revisão por campo",
    )

    differences = sorted(
        comparison_results["difference_count_by_field"].items(),
        key=lambda item: item[1],
        reverse=True,
    )
    review_differences = sorted(
        comparison_results["review_count_by_field"].items(),
        key=lambda item: item[1],
        reverse=True,
    )

    max_detail_rows = max(len(differences), len(review_differences))
    for offset in range(max_detail_rows):
        current_row = details_start_row + 1 + offset

        if offset < len(differences):
            field_name, count = differences[offset]
            worksheet.merge_cells(
                start_row=current_row,
                start_column=1,
                end_row=current_row,
                end_column=2,
            )
            worksheet.cell(
                row=current_row,
                column=1,
                value=field_name,
            )
            worksheet.cell(
                row=current_row,
                column=3,
                value=count,
            )
            for column_number in range(1, 4):
                cell = worksheet.cell(row=current_row, column=column_number)
                cell.fill = RED_FILL
                cell.font = Font(name="Aptos", size=10, color="1F1F1F")
                cell.alignment = Alignment(vertical="center")
            worksheet.cell(row=current_row, column=3).alignment = Alignment(
                horizontal="right",
                vertical="center",
            )
            worksheet.cell(row=current_row, column=3).number_format = "#,##0"

        if offset < len(review_differences):
            field_name, count = review_differences[offset]
            worksheet.merge_cells(
                start_row=current_row,
                start_column=5,
                end_row=current_row,
                end_column=6,
            )
            worksheet.cell(
                row=current_row,
                column=5,
                value=field_name,
            )
            worksheet.cell(
                row=current_row,
                column=7,
                value=count,
            )
            for column_number in range(5, 8):
                cell = worksheet.cell(row=current_row, column=column_number)
                cell.fill = YELLOW_FILL
                cell.font = Font(name="Aptos", size=10, color="1F1F1F")
                cell.alignment = Alignment(vertical="center")
            worksheet.cell(row=current_row, column=7).alignment = Alignment(
                horizontal="right",
                vertical="center",
            )
            worksheet.cell(row=current_row, column=7).number_format = "#,##0"

        worksheet.row_dimensions[current_row].height = 20

    # Larguras do painel principal
    widths = {
        "A": 18,
        "B": 18,
        "C": 14,
        "D": 4,
        "E": 18,
        "F": 18,
        "G": 14,
        "H": 4,
        "I": 16,
        "J": 16,
        "K": 16,
        "L": 16,
    }
    for column_letter, width in widths.items():
        worksheet.column_dimensions[column_letter].width = width

    # Fontes auxiliares dos gráficos ficam fora da área gerencial.
    for column_letter in ("X", "Y", "AA", "AB", "AD", "AE"):
        worksheet.column_dimensions[column_letter].width = 2

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=worksheet.max_row,
        min_col=24,
        max_col=31,
    ):
        for cell in row:
            cell.font = Font(color="FFFFFF")

    worksheet.freeze_panes = "A4"
    worksheet.auto_filter.ref = f"A{header_row}:F{row_number - 1}"
    worksheet.print_area = f"A1:L{details_start_row + max_detail_rows}"
    worksheet.sheet_view.zoomScale = 85

    return worksheet

def style_merged_range(
    worksheet,
    cell_range,
    fill,
    font,
    horizontal="center",
    vertical="center",
):
    worksheet.merge_cells(cell_range)

    top_left_cell = worksheet[
        cell_range.split(":")[0]
    ]

    top_left_cell.fill = fill
    top_left_cell.font = font
    top_left_cell.alignment = Alignment(
        horizontal=horizontal,
        vertical=vertical,
        wrap_text=True,
    )

    for row in worksheet[cell_range]:
        for cell in row:
            cell.fill = fill


def create_kpi_card(
    worksheet,
    start_column,
    end_column,
    label_row,
    value_row,
    label,
    value,
    fill,
):
    label_range = (
        f"{get_column_letter(start_column)}{label_row}:"
        f"{get_column_letter(end_column)}{label_row}"
    )
    value_range = (
        f"{get_column_letter(start_column)}{value_row}:"
        f"{get_column_letter(end_column)}{value_row}"
    )

    style_merged_range(
        worksheet,
        label_range,
        fill,
        Font(
            name="Aptos",
            color="FFFFFF",
            bold=True,
            size=9,
        ),
    )
    style_merged_range(
        worksheet,
        value_range,
        fill,
        Font(
            name="Aptos Display",
            color="FFFFFF",
            bold=True,
            size=20,
        ),
    )
    worksheet.cell(
        row=label_row,
        column=start_column,
        value=label,
    )
    worksheet.cell(
        row=value_row,
        column=start_column,
        value=value,
    )
    worksheet.cell(
        row=value_row,
        column=start_column,
    ).number_format = "#,##0"
    worksheet.row_dimensions[label_row].height = 22
    worksheet.row_dimensions[value_row].height = 34

def add_kpi_cards(
    worksheet,
    base_records,
    cigam_records,
    comparison_results,
):
    paired_count = len(comparison_results["comparisons"])
    divergent_count = len(comparison_results["divergent"])
    review_count = len(comparison_results["review_pending"])
    without_difference_count = len(
        comparison_results["without_difference"]
    )
    unresolved_count = len(comparison_results["unresolved"])
    invoice_not_found_count = len(
        comparison_results["invoice_not_found"]
    )
    unused_base_count = len(comparison_results["unused_base"])

    cards = [
        (1, 2, "BASE FISCAL", len(base_records), DASHBOARD_BLUE_FILL),
        (3, 4, "CIGAM", len(cigam_records), DASHBOARD_BLUE_FILL),
        (5, 6, "PARES ASSOCIADOS", paired_count, DASHBOARD_GREEN_FILL),
        (7, 8, "DIVERGÊNCIAS", divergent_count, DASHBOARD_RED_FILL),
        (9, 10, "EM REVISÃO", review_count, DASHBOARD_YELLOW_FILL),
        (
            11,
            12,
            "SEM DIVERGÊNCIAS",
            without_difference_count,
            DASHBOARD_GREEN_FILL,
        ),
    ]

    for start_column, end_column, label, value, fill in cards:
        create_kpi_card(
            worksheet=worksheet,
            start_column=start_column,
            end_column=end_column,
            label_row=4,
            value_row=5,
            label=label,
            value=value,
            fill=fill,
        )

    secondary_cards = [
        (
            1,
            4,
            "MATCHES NÃO RESOLVIDOS",
            unresolved_count,
            DASHBOARD_ORANGE_FILL,
        ),
        (
            5,
            8,
            "NOTAS NÃO ENCONTRADAS",
            invoice_not_found_count,
            DASHBOARD_RED_FILL,
        ),
        (
            9,
            12,
            "BASE NÃO UTILIZADA",
            unused_base_count,
            DASHBOARD_GRAY_FILL,
        ),
    ]

    for start_column, end_column, label, value, fill in secondary_cards:
        create_kpi_card(
            worksheet=worksheet,
            start_column=start_column,
            end_column=end_column,
            label_row=7,
            value_row=8,
            label=label,
            value=value,
            fill=fill,
        )

    worksheet.row_dimensions[6].height = 8
    worksheet.row_dimensions[9].height = 8
    worksheet.row_dimensions[10].height = 8

def write_chart_data(
    worksheet,
    start_row,
    start_column,
    title,
    data,
):
    worksheet.cell(row=start_row, column=start_column, value=title)
    worksheet.cell(
        row=start_row,
        column=start_column + 1,
        value="Quantidade",
    )

    for position, (label, value) in enumerate(
        data,
        start=start_row + 1,
    ):
        worksheet.cell(
            row=position,
            column=start_column,
            value=label,
        )
        worksheet.cell(
            row=position,
            column=start_column + 1,
            value=int(value),
        )

    return start_row + 1, start_row + len(data)

def add_result_doughnut_chart(
    worksheet,
    comparison_results,
):
    chart_data = [
        (
            "Divergências confirmadas",
            len(comparison_results["divergent"]),
        ),
        (
            "Somente revisão",
            len(comparison_results["review_pending"]),
        ),
        (
            "Sem divergências",
            len(comparison_results["without_difference"]),
        ),
    ]

    first_data_row, last_data_row = write_chart_data(
        worksheet=worksheet,
        start_row=2,
        start_column=24,
        title="Resultado",
        data=chart_data,
    )

    chart = DoughnutChart()
    chart.title = "Resultado dos pares associados"
    chart.style = 10
    chart.holeSize = 58
    chart.height = 7.3
    chart.width = 13.7

    data = Reference(
        worksheet,
        min_col=25,
        min_row=first_data_row,
        max_row=last_data_row,
    )
    categories = Reference(
        worksheet,
        min_col=24,
        min_row=first_data_row,
        max_row=last_data_row,
    )
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(categories)

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showPercent = True
    chart.dataLabels.showCatName = False
    chart.dataLabels.showSerName = False
    chart.dataLabels.showLegendKey = False
    chart.dataLabels.showLeaderLines = True
    chart.legend.position = "b"

    worksheet.add_chart(chart, "A11")

def add_horizontal_bar_chart(
    worksheet,
    chart_title,
    source_data,
    helper_start_row,
    helper_start_column,
    chart_position,
    chart_color,
    top_limit=8,
):
    ordered_data = sorted(
        source_data.items(),
        key=lambda item: item[1],
        reverse=True,
    )
    top_data = ordered_data[:top_limit]

    if not top_data:
        top_data = [("Sem registros", 0)]

    first_data_row, last_data_row = write_chart_data(
        worksheet=worksheet,
        start_row=helper_start_row,
        start_column=helper_start_column,
        title="Campo",
        data=top_data,
    )

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = chart_title
    chart.height = 7.3
    chart.width = 13.7
    chart.gapWidth = 55

    data = Reference(
        worksheet,
        min_col=helper_start_column + 1,
        min_row=first_data_row,
        max_row=last_data_row,
    )
    categories = Reference(
        worksheet,
        min_col=helper_start_column,
        min_row=first_data_row,
        max_row=last_data_row,
    )
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(categories)

    chart.dataLabels = DataLabelList()

    chart.dataLabels = DataLabelList()

    # Mostra somente a quantidade no final da barra.
    chart.dataLabels.showVal = True

    # O nome do campo será mostrado pelo eixo vertical,
    # à esquerda da barra.
    chart.dataLabels.showCatName = False

    # Evita textos como "Série1".
    chart.dataLabels.showSerName = False
    chart.dataLabels.showLegendKey = False
    chart.dataLabels.showPercent = False

    # Número depois da barra.
    chart.dataLabels.dLblPos = "outEnd"

    chart.legend = None
    chart.x_axis.title = None
    chart.y_axis.title = None

    # Mantém visíveis os nomes dos campos no eixo vertical.
    chart.y_axis.delete = False
    chart.y_axis.tickLblPos = "nextTo"

    # Mantém o eixo numérico visível.
    chart.x_axis.delete = False
    chart.x_axis.tickLblPos = "nextTo"


    if chart.series:
        series = chart.series[0]
        series.graphicalProperties.solidFill = chart_color
        series.graphicalProperties.line.solidFill = chart_color

    worksheet.add_chart(chart, chart_position)

def add_dashboard_charts(
    worksheet,
    comparison_results,
):
    add_result_doughnut_chart(
        worksheet=worksheet,
        comparison_results=comparison_results,
    )

    add_horizontal_bar_chart(
        worksheet=worksheet,
        chart_title="Top 8 divergências confirmadas por campo",
        source_data=comparison_results["difference_count_by_field"],
        helper_start_row=2,
        helper_start_column=27,
        chart_position="G11",
        chart_color="C00000",
        top_limit=8,
    )

    add_horizontal_bar_chart(
        worksheet=worksheet,
        chart_title="Top 8 diferenças em revisão por campo",
        source_data=comparison_results["review_count_by_field"],
        helper_start_row=2,
        helper_start_column=30,
        chart_position="A27",
        chart_color="BF9000",
        top_limit=8,
    )

def add_dashboard_legend(
    worksheet,
    start_row=28,
):
    style_merged_range(
        worksheet,
        f"G{start_row}:L{start_row}",
        HEADER_FILL,
        HEADER_FONT,
    )
    worksheet.cell(
        row=start_row,
        column=7,
        value="Legenda de cores",
    )

    legend_items = [
        ("Vermelho", "Divergência confirmada", RED_FILL),
        ("Amarelo", "Diferença pendente de revisão fiscal", YELLOW_FILL),
        (
            "Laranja",
            "Match por eliminação com confiança baixa",
            LOW_CONFIDENCE_FILL,
        ),
        ("Verde", "Registro sem divergência", GREEN_FILL),
        ("Azul", "Cabeçalhos, títulos e indicadores", HEADER_FILL),
    ]

    for legend_row, (color_name, description, fill) in enumerate(
        legend_items,
        start=start_row + 1,
    ):
        worksheet.merge_cells(
            start_row=legend_row,
            start_column=7,
            end_row=legend_row,
            end_column=8,
        )
        worksheet.merge_cells(
            start_row=legend_row,
            start_column=9,
            end_row=legend_row,
            end_column=12,
        )
        color_cell = worksheet.cell(
            row=legend_row,
            column=7,
            value=color_name,
        )
        color_cell.fill = fill
        color_cell.font = Font(
            name="Aptos",
            bold=True,
            color="FFFFFF" if color_name != "Amarelo" else "1F1F1F",
        )
        color_cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )
        for column_number in range(7, 9):
            worksheet.cell(row=legend_row, column=column_number).fill = fill

        description_cell = worksheet.cell(
            row=legend_row,
            column=9,
            value=description,
        )
        description_cell.font = Font(
            name="Aptos",
            size=10,
            color="1F1F1F",
        )
        description_cell.fill = PatternFill(
            fill_type="solid",
            fgColor="F3F6FA",
        )
        description_cell.alignment = Alignment(
            vertical="center",
            wrap_text=True,
        )
        for column_number in range(9, 13):
            worksheet.cell(
                row=legend_row,
                column=column_number,
            ).fill = PatternFill(
                fill_type="solid",
                fgColor="F3F6FA",
            )
        worksheet.row_dimensions[legend_row].height = 23

def create_workbook(
    base_records,
    cigam_records,
    matching_results,
    comparison_results,
):
    workbook = Workbook()

    default_sheet = workbook.active
    workbook.remove(default_sheet)

    create_summary_sheet(
        workbook,
        base_records,
        cigam_records,
        matching_results,
        comparison_results,
    )

    create_comparison_sheet(
        workbook,
        "Divergencias",
        comparison_results["divergent"],
    )

    create_comparison_sheet(
        workbook,
        "Revisao",
        comparison_results["review_pending"],
    )

    write_simple_records_sheet(
        workbook,
        "Nao_Resolvidos",
        comparison_results["unresolved"],
        "cigam",
    )

    write_simple_records_sheet(
        workbook,
        "Notas_Nao_Encontradas",
        comparison_results["invoice_not_found"],
        "cigam",
    )

    write_simple_records_sheet(
        workbook,
        "Base_Nao_Utilizada",
        comparison_results["unused_base"],
        "base",
    )

    return workbook


def main():
    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True,
    )

    print()
    print("=" * 80)
    print("CONFIGURAÇÃO DO RELATÓRIO")
    print("=" * 80)

    if REPORT_MODE == "DAILY":
        print("Modo de processamento: DIÁRIO")
        print(
            "Carregando registros do CIGAM "
            "referentes ao dia anterior..."
        )

        cigam_records, target_date = (
            load_daily_cigam_records()
        )

        period_description = (
            target_date.strftime("%d/%m/%Y")
        )

        print(
            f"Data de entrada considerada: "
            f"{period_description}"
        )

    elif REPORT_MODE == "MONTHLY":
        print("Modo de processamento: MENSAL")
        print(
            "Carregando registros do CIGAM "
            "referentes ao período informado..."
        )

        (
            cigam_records,
            start_date,
            end_date,
        ) = load_period_cigam_records(
            REPORT_START_DATE,
            REPORT_END_DATE,
        )

        period_description = (
            f"{start_date.strftime('%d/%m/%Y')} "
            f"até "
            f"{end_date.strftime('%d/%m/%Y')}"
        )

        print(
            f"Período de entrada considerado: "
            f"{period_description}"
        )

    else:
        raise ValueError(
            f"REPORT_MODE inválido: "
            f"{REPORT_MODE!r}. "
            f"Utilize 'DAILY' ou 'MONTHLY'."
        )

    print(
        f"Registros CIGAM encontrados: "
        f"{len(cigam_records)}"
    )

    if cigam_records:
        print(
            "Carregando somente os registros relevantes "
            "da Base Fiscal..."
        )

        base_records = (
            load_relevant_base_records(
                cigam_records
            )
        )

        print(
            f"Registros relevantes da Base Fiscal: "
            f"{len(base_records)}"
        )

    else:
        print(
            "Nenhum registro encontrado "
            "para o período."
        )

        print(
            "A Base Fiscal não será carregada."
        )

        base_records = []

    print("Executando matching...")

    matching_results = analyze_all_records(
        base_records,
        cigam_records,
    )

    print(
        "Calculando grupos consolidados "
        "de ICMS..."
    )

    icms_groups = build_icms_groups(
        cigam_records
    )

    print("Comparando campos...")

    comparison_results = compare_matched_records(
        matching_results=matching_results,
        icms_groups=icms_groups,
    )

    print("Criando arquivo Excel...")

    workbook = create_workbook(
        base_records,
        cigam_records,
        matching_results,
        comparison_results,
    )

    workbook.save(
        OUTPUT_FILE
    )

    print()
    print("=" * 80)
    print("ARQUIVO GERADO")
    print("=" * 80)
    print(OUTPUT_FILE)
    print()

    print(
        f"Modo processado: "
        f"{REPORT_MODE}"
    )

    print(
        f"Período processado: "
        f"{period_description}"
    )

    print(
        f"Registros CIGAM processados: "
        f"{len(cigam_records)}"
    )

    print(
        f"Differences: "
        f"{len(comparison_results['divergent'])}"
    )

    print(
        f"Review: "
        f"{len(comparison_results['review_pending'])}"
    )

    print(
        f"Unresolved: "
        f"{len(comparison_results['unresolved'])}"
    )

    print(
        f"Invoice not found: "
        f"{len(comparison_results['invoice_not_found'])}"
    )

    print(
        f"Unused Base: "
        f"{len(comparison_results['unused_base'])}"
    )


if __name__ == "__main__":
    main()