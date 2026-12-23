from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any
from .normalizer import (
    normalize_business_unit,
    normalize_date,
    normalize_document,
    normalize_fiscal_classification,
    normalize_invoice_number,
)
from .matcher import (
    analyze_all_records,
    load_daily_cigam_records,
    load_relevant_base_records,
)
from .comparison_rules import (
    RULE_COMPARE,
    RULE_REVIEW,
    get_comparison_fields,
    get_review_fields,
    get_rule,
)
from .icms_rules import (
    STATUS_CORRETO,
    STATUS_ERRADO,
    STATUS_REVISAO,
    validate_icms_cst,
)


IDENTIFICATION_FIELDS = {
    "CD_UNI_NEG",
    "NF",
    "CNPJ_CPF",
    "DATA_EMISSAO",
}


NUMERIC_FIELDS = {
    "QTD_ENTRADA",
    "VLR_ENTRADA",
    "VLR_FRETE",
    "VLR_DESCONTO",
    "BASE_ICMS",
    "VLR_ICMS",
    "ICMS_NAO_TRI",
    "ICMS_OUTROS",
    "ICMS_NAO_DEST",
    "PIS_NAO_DEST",
    "COFINS_NAO_DEST",
    "BASE_PIS_COFINS",
    "VLR_PIS",
    "VLR_COFINS",
    "VLR_IPI",
    "IPI_NAO_TRI",
    "IPI_OUTROS",
    "VLR_PIS_RET",
    "VLR_COFINS_RET",
    "VLR_CSLL_RET",
    "VLR_IRRF_RET",
    "VLR_ISS_RET",
    "VLR_INSS_RET",
    "VLR_DIF_ALIQUOTA",
}


LOW_CONFIDENCE_MATCH_STATUSES = {
    "MATCH_POR_ELIMINACAO",
}


ICMS_CST_FIELD = "CTS_ICMS"
ICMS_VALUE_FIELD = "VLR_ICMS"
ICMS_OUTROS_FIELD = "ICMS_OUTROS"
ICMS_NAO_TRI_FIELD = "ICMS_NAO_TRI"
ICMS_BASE_FIELD = "BASE_ICMS"
ICMS_PRODUCT_VALUE_FIELD = "VLR_ENTRADA"


ICMS_OUTROS_PRODUCT_VALUE_CSTS = {
    "051",
    "054",
    "060",
    "090",
    "101",
    "102",
}

ICMS_NAO_TRI_PRODUCT_VALUE_CSTS = {
    "040",
    "041",
}

ICMS_NAO_TRI_DIFFERENCE_CSTS = {
    "020",
}

MONETARY_QUANTIZER = Decimal("0.00001")


def normalize_text(value: Any) -> str:
    if value is None:
        return ""

    return str(value).strip()


def normalize_numeric_value(
    value: Any,
) -> Decimal | str:
    if value is None or value == "":
        return Decimal("0")

    if isinstance(value, bool):
        return str(value)

    try:
        decimal_value = Decimal(
            str(value).strip()
        )

        return decimal_value.quantize(
            MONETARY_QUANTIZER
        )

    except (InvalidOperation, ValueError):
        return normalize_text(value)


def normalize_icms_value(
    value: Any,
) -> Decimal | None:
    if value is None:
        return None

    text = str(value).strip()

    if not text:
        return None

    try:
        decimal_value = Decimal(text)

        return decimal_value.quantize(
            MONETARY_QUANTIZER
        )

    except (InvalidOperation, ValueError):
        return None


def normalize_icms_group_value(
    value: Any,
) -> Decimal | None:
    if value is None:
        return None

    text = str(value).strip()

    if not text:
        return None

    try:
        decimal_value = Decimal(text)

        return decimal_value.quantize(
            MONETARY_QUANTIZER
        )

    except (InvalidOperation, ValueError):
        return None


def normalize_field_value(
    field_name: str,
    value: Any,
) -> Any:
    if field_name == "CD_UNI_NEG":
        return normalize_business_unit(value)

    if field_name == "NF":
        return normalize_invoice_number(value)

    if field_name == "CNPJ_CPF":
        return normalize_document(value)

    if field_name in {
        "DATA_EMISSAO",
        "DATA_ENTRADA",
    }:
        return normalize_date(value)

    if field_name == "CD_CLASS_FISCAL":
        return normalize_fiscal_classification(value)

    if field_name in NUMERIC_FIELDS:
        return normalize_numeric_value(value)

    return normalize_text(value)


def values_are_equal(
    field_name: str,
    base_value: Any,
    cigam_value: Any,
) -> bool:
    normalized_base = normalize_field_value(
        field_name,
        base_value,
    )

    normalized_cigam = normalize_field_value(
        field_name,
        cigam_value,
    )

    return normalized_base == normalized_cigam


def format_value_for_display(
    value: Any,
) -> Any:
    if isinstance(value, (datetime, date)):
        return value

    return value


# ============================================================
# CAMPOS AUXILIARES DAS REGRAS DE ICMS
# ============================================================

def get_first_record_value(
    record: dict,
    field_names: tuple[str, ...],
) -> Any:

    for field_name in field_names:
        if field_name not in record:
            continue

        value = record.get(field_name)

        if value is None:
            continue

        if str(value).strip() == "":
            continue

        return value

    return None


def get_icms_cfop(
    base_record: dict,
    cigam_record: dict,
) -> Any:

    field_names = (
        "CD_DESC_CFOP",
    )

    base_cfop = get_first_record_value(
        base_record,
        field_names,
    )

    if base_cfop is not None:
        return base_cfop

    return get_first_record_value(
        cigam_record,
        field_names,
    )


def get_icms_to(
    base_record: dict,
    cigam_record: dict,
) -> Any:

    field_names = (
        "CD_DESC_TIPO_OPERACAO",
    )

    cigam_to = get_first_record_value(
        cigam_record,
        field_names,
    )

    if cigam_to is not None:
        return cigam_to

    return get_first_record_value(
        base_record,
        field_names,
    )


def is_xml_csosn(
    base_record: dict,
    xml_icms_code: Any,
) -> bool:

    code_text = normalize_text(
        xml_icms_code
    ).upper()

    if "CSOSN" in code_text:
        return True

    digits = "".join(
        character
        for character in code_text
        if character.isdigit()
    )

    if digits in {
        "101",
        "102",
    }:
        return True

    regime_value = get_first_record_value(
        base_record,
        (
            "TIPO_TRIBUTACAO_ICMS",
            "TIPO_ICMS",
            "REGIME_TRIBUTARIO",
        ),
    )

    regime_text = normalize_text(
        regime_value
    ).upper()

    return "CSOSN" in regime_text


# ============================================================
# VALIDAÇÃO ESPECÍFICA DO CST/CSOSN DO ICMS
# ============================================================

def validate_pair_icms_cst(
    base_record: dict,
    cigam_record: dict,
):

    xml_icms_code = base_record.get(
        ICMS_CST_FIELD
    )

    cigam_icms_code = cigam_record.get(
        ICMS_CST_FIELD
    )

    cfop = get_icms_cfop(
        base_record=base_record,
        cigam_record=cigam_record,
    )

    to = get_icms_to(
        base_record=base_record,
        cigam_record=cigam_record,
    )

    csosn = is_xml_csosn(
        base_record=base_record,
        xml_icms_code=xml_icms_code,
    )

    return validate_icms_cst(
        xml_cst=xml_icms_code,
        cigam_cst=cigam_icms_code,
        cfop=cfop,
        to=to,
        is_csosn=csosn,
    )


def build_icms_cst_difference(
    validation_result,
    base_value: Any,
    cigam_value: Any,
) -> dict:

    if validation_result.status == STATUS_ERRADO:
        rule = RULE_COMPARE

    else:
        rule = RULE_REVIEW

    return {
        "field": ICMS_CST_FIELD,
        "rule": rule,
        "strategy": "ICMS_FISCAL_RULE",
        "description": (
            "Validação fiscal do CST/CSOSN do ICMS"
        ),
        "base_value": format_value_for_display(
            base_value
        ),
        "cigam_value": format_value_for_display(
            cigam_value
        ),
        "normalized_base": (
            validation_result.xml_cst
        ),
        "normalized_cigam": (
            validation_result.cigam_cst
        ),
        "expected_value": (
            validation_result.expected_cigam_cst
        ),
        "cfop": validation_result.cfop,
        "to": validation_result.to,
        "status": validation_result.status,
        "reason": validation_result.reason,
    }


def add_icms_cst_validation(
    base_record: dict,
    cigam_record: dict,
    differences: list,
    review_differences: list,
):

    validation_result = validate_pair_icms_cst(
        base_record=base_record,
        cigam_record=cigam_record,
    )

    if validation_result.status == STATUS_CORRETO:
        return validation_result

    difference = build_icms_cst_difference(
        validation_result=validation_result,
        base_value=base_record.get(
            ICMS_CST_FIELD
        ),
        cigam_value=cigam_record.get(
            ICMS_CST_FIELD
        ),
    )

    if validation_result.status == STATUS_ERRADO:
        differences.append(difference)

    elif validation_result.status == STATUS_REVISAO:
        review_differences.append(difference)

    return validation_result


def validate_pair_vlr_icms(
    base_record: dict,
    cigam_record: dict,
) -> dict:

    base_raw = base_record.get(
        ICMS_VALUE_FIELD
    )

    cigam_raw = cigam_record.get(
        ICMS_VALUE_FIELD
    )

    base_value = normalize_icms_value(
        base_raw
    )

    cigam_value = normalize_icms_value(
        cigam_raw
    )

    if base_value is None:
        return {
            "status": STATUS_REVISAO,
            "expected_value": None,
            "found_value": cigam_value,
            "reason": (
                "VLR_ICMS da Base Fiscal/XML "
                "ausente ou inválido."
            ),
        }

    if cigam_value is None:
        return {
            "status": STATUS_REVISAO,
            "expected_value": base_value,
            "found_value": None,
            "reason": (
                "VLR_ICMS do CIGAM "
                "ausente ou inválido."
            ),
        }

    if base_value == cigam_value:
        return {
            "status": STATUS_CORRETO,
            "expected_value": base_value,
            "found_value": cigam_value,
            "reason": (
                "VLR_ICMS do CIGAM de acordo "
                "com o valor informado no XML."
            ),
        }

    return {
        "status": STATUS_ERRADO,
        "expected_value": base_value,
        "found_value": cigam_value,
        "reason": (
            "VLR_ICMS divergente. "
            f"Esperado: {base_value}. "
            f"Encontrado: {cigam_value}."
        ),
    }


def add_vlr_icms_validation(
    base_record: dict,
    cigam_record: dict,
    differences: list,
    review_differences: list,
) -> dict:

    result = validate_pair_vlr_icms(
        base_record=base_record,
        cigam_record=cigam_record,
    )

    if result["status"] == STATUS_CORRETO:
        return result

    difference = {
        "field": ICMS_VALUE_FIELD,
        "rule": (
            RULE_COMPARE
            if result["status"] == STATUS_ERRADO
            else RULE_REVIEW
        ),
        "strategy": "ICMS_VALUE_RULE",
        "description": (
            "Comparação do VLR_ICMS "
            "XML x CIGAM"
        ),
        "base_value": base_record.get(
            ICMS_VALUE_FIELD
        ),
        "cigam_value": cigam_record.get(
            ICMS_VALUE_FIELD
        ),
        "normalized_base": (
            result["expected_value"]
        ),
        "normalized_cigam": (
            result["found_value"]
        ),
        "expected_value": (
            result["expected_value"]
        ),
        "status": result["status"],
        "reason": result["reason"],
    }

    if result["status"] == STATUS_ERRADO:
        differences.append(difference)

    else:
        review_differences.append(difference)

    return result


# ============================================================
# COMPARAÇÃO DO PAR
# ============================================================

def compare_pair(
    match: dict,
    icms_groups: dict,
) -> dict:
    base_record = match["base"]
    cigam_record = match["cigam"]
    match_status = match["status"]

    differences = []
    review_differences = []

    comparison_fields = get_comparison_fields()
    review_fields = get_review_fields()

    fields_to_analyze = (
        comparison_fields
        + review_fields
    )

    fields_to_analyze = [
        field_name
        for field_name in fields_to_analyze
        if field_name not in {
            ICMS_CST_FIELD,
            ICMS_VALUE_FIELD,
            ICMS_OUTROS_FIELD,
            ICMS_NAO_TRI_FIELD,
        }
    ]

    modelo_formulario = normalize_text(
        cigam_record.get("MODELO_FORMULARIO")
    )
    is_servico = modelo_formulario in {"1", "01"}

    for field_name in fields_to_analyze:
        if is_servico and field_name == "CD_CLASS_FISCAL":
            continue
        base_value = base_record.get(
            field_name
        )

        cigam_value = cigam_record.get(
            field_name
        )

        equal = values_are_equal(
            field_name,
            base_value,
            cigam_value,
        )

        if equal:
            continue

        field_rule = get_rule(
            field_name
        )

        difference = {
            "field": field_name,
            "rule": field_rule["rule"],
            "strategy": field_rule["strategy"],
            "description": field_rule[
                "description"
            ],
            "base_value": (
                format_value_for_display(
                    base_value
                )
            ),
            "cigam_value": (
                format_value_for_display(
                    cigam_value
                )
            ),
            "normalized_base": (
                normalize_field_value(
                    field_name,
                    base_value,
                )
            ),
            "normalized_cigam": (
                normalize_field_value(
                    field_name,
                    cigam_value,
                )
            ),
        }

        if field_rule["rule"] == RULE_COMPARE:
            differences.append(
                difference
            )

        elif field_rule["rule"] == RULE_REVIEW:
            review_differences.append(
                difference
            )

    icms_cst_validation = add_icms_cst_validation(
        base_record=base_record,
        cigam_record=cigam_record,
        differences=differences,
        review_differences=review_differences,
    )

    vlr_icms_validation = add_vlr_icms_validation(
        base_record=base_record,
        cigam_record=cigam_record,
        differences=differences,
        review_differences=review_differences,
    )

    icms_group_validation = (
        add_icms_group_validation(
            cigam_record=cigam_record,
            icms_groups=icms_groups,
            differences=differences,
            review_differences=review_differences,
        )
    )

    if differences:
        comparison_status = "DIVERGENTE"

    elif review_differences:
        comparison_status = "REVISAO_PENDENTE"

    else:
        comparison_status = "SEM_DIVERGENCIA"

    if (
        match_status
        in LOW_CONFIDENCE_MATCH_STATUSES
    ):
        confidence = "BAIXA"

    elif match_status in {
        "MATCH_DUPLICADO_SEQUENCIAL",
        "MATCH_DUPLICADO_SEM_NCM",
        "MATCH_DESEMPATADO_POR_VALOR",
    }:
        confidence = "MEDIA"

    else:
        confidence = "ALTA"

    return {
        "comparison_status": comparison_status,
        "match_status": match_status,
        "match_confidence": confidence,
        "invoice_key": match["invoice_key"],
        "base_row": base_record.get(
            "_EXCEL_ROW"
        ),
        "cigam_row": cigam_record.get(
            "_EXCEL_ROW"
        ),
        "business_unit": cigam_record.get(
            "CD_UNI_NEG"
        ),
        "invoice_number": cigam_record.get(
            "NF"
        ),
        "document": cigam_record.get(
            "CNPJ_CPF"
        ),
        "emission_date": cigam_record.get(
            "DATA_EMISSAO"
        ),
        "base_item_key": base_record.get(
            "CHAVE_ITEM"
        ),
        "base_record": base_record,
        "cigam_record": cigam_record,
        "differences": differences,
        "review_differences": (
            review_differences
        ),
        "different_fields": [
            difference["field"]
            for difference in differences
        ],
        "review_fields": [
            difference["field"]
            for difference in review_differences
        ],
        "difference_count": len(
            differences
        ),
        "review_difference_count": len(
            review_differences
        ),
        "status_cst": (
            icms_cst_validation.status
        ),
        "cst_xml": (
            icms_cst_validation.xml_cst
        ),
        "cst_cigam": (
            icms_cst_validation.cigam_cst
        ),
        "cst_expected": (
            icms_cst_validation
            .expected_cigam_cst
        ),
        "cst_cfop": (
            icms_cst_validation.cfop
        ),
        "cst_to": (
            icms_cst_validation.to
        ),
        "cst_reason": (
            icms_cst_validation.reason
        ),
        "status_vlr_icms": (
            vlr_icms_validation["status"]
        ),
        "vlr_icms_expected": (
            vlr_icms_validation[
                "expected_value"
            ]
        ),
        "vlr_icms_cigam": (
            vlr_icms_validation[
                "found_value"
            ]
        ),
        "vlr_icms_reason": (
            vlr_icms_validation["reason"]
        ),
        "status_icms_outros": (
            icms_group_validation[
                "icms_outros"
            ]["status"]
        ),
        "icms_outros_expected": (
            icms_group_validation[
                "icms_outros"
            ]["expected_value"]
        ),
        "icms_outros_cigam": (
            icms_group_validation[
                "icms_outros"
            ]["found_value"]
        ),
        "icms_outros_reason": (
            icms_group_validation[
                "icms_outros"
            ]["reason"]
        ),

        "status_icms_nao_tri": (
            icms_group_validation[
                "icms_nao_tri"
            ]["status"]
        ),
        "icms_nao_tri_expected": (
            icms_group_validation[
                "icms_nao_tri"
            ]["expected_value"]
        ),
        "icms_nao_tri_cigam": (
            icms_group_validation[
                "icms_nao_tri"
            ]["found_value"]
        ),
        "icms_nao_tri_reason": (
            icms_group_validation[
                "icms_nao_tri"
            ]["reason"]
        ),
    }

# ============================================================
# AGRUPAMENTO CONSOLIDADO DE ICMS NO CIGAM
# ============================================================

def build_icms_group_key(
    cigam_record: dict,
) -> tuple:

    business_unit = normalize_business_unit(
        cigam_record.get("CD_UNI_NEG")
    )

    invoice_number = normalize_invoice_number(
        cigam_record.get("NF")
    )

    document = normalize_document(
        cigam_record.get("CNPJ_CPF")
    )

    emission_date = normalize_date(
        cigam_record.get("DATA_EMISSAO")
    )

    model = normalize_text(
        cigam_record.get(
            "MODELO_FORMULARIO"
        )
    )

    cst = normalize_text(
        cigam_record.get(
            ICMS_CST_FIELD
        )
    )

    if cst.isdigit():
        cst = cst.zfill(3)

    return (
        business_unit,
        invoice_number,
        document,
        emission_date,
        model,
        cst,
    )


def calculate_icms_group(
    group_key: tuple,
    records: list[dict],
) -> dict:

    (
        business_unit,
        invoice_number,
        document,
        emission_date,
        model,
        cst,
    ) = group_key

    total_product_value = Decimal(
        "0.00000"
    )

    total_base_icms = Decimal(
        "0.00000"
    )

    missing_product_value = False
    missing_base_icms = False

    for record in records:
        product_value = (
            normalize_icms_group_value(
                record.get(
                    ICMS_PRODUCT_VALUE_FIELD
                )
            )
        )

        if product_value is None:
            missing_product_value = True

        else:
            total_product_value += (
                product_value
            )

        if cst == "020":
            base_icms = (
                normalize_icms_group_value(
                    record.get(
                        ICMS_BASE_FIELD
                    )
                )
            )

            if base_icms is None:
                missing_base_icms = True

            else:
                total_base_icms += (
                    base_icms
                )

    total_product_value = (
        total_product_value.quantize(
            MONETARY_QUANTIZER
        )
    )

    total_base_icms = (
        total_base_icms.quantize(
            MONETARY_QUANTIZER
        )
    )

    expected_icms_outros = None
    expected_icms_nao_tri = None

    status = STATUS_CORRETO
    reason = (
        "Valores esperados calculados "
        "com sucesso."
    )

    if cst in ICMS_OUTROS_PRODUCT_VALUE_CSTS:

        if missing_product_value:
            status = STATUS_REVISAO
            reason = (
                "VLR_ENTRADA ausente ou inválido "
                "em pelo menos um item do grupo."
            )

        else:
            expected_icms_outros = (
                total_product_value
            )

            expected_icms_nao_tri = Decimal(
                "0.00000"
            )

    elif cst in ICMS_NAO_TRI_DIFFERENCE_CSTS:

        expected_icms_outros = total_product_value

        if missing_product_value:
            status = STATUS_REVISAO
            reason = (
                "VLR_ENTRADA ausente ou inválido "
                "em pelo menos um item do grupo "
                "CST 020."
            )

        elif missing_base_icms:
            status = STATUS_REVISAO
            reason = (
                "BASE_ICMS ausente ou inválida "
                "em pelo menos um item do grupo "
                "CST 020."
            )

        else:
            expected_icms_nao_tri = (
                total_product_value
                - total_base_icms
            ).quantize(
                MONETARY_QUANTIZER
            )

    elif cst in ICMS_NAO_TRI_PRODUCT_VALUE_CSTS:

        expected_icms_outros = Decimal(
            "0.00000"
        )

        if missing_product_value:
            status = STATUS_REVISAO
            reason = (
                "VLR_ENTRADA ausente ou inválido "
                "em pelo menos um item do grupo."
            )

        else:
            expected_icms_nao_tri = (
                total_product_value
            )

    else:
        status = STATUS_REVISAO

        reason = (
            f"CST/CSOSN {cst!r} do CIGAM "
            "sem regra cadastrada para "
            "ICMS_OUTROS e ICMS_NAO_TRI."
        )

    return {
        "group_key": group_key,
        "business_unit": business_unit,
        "invoice_number": invoice_number,
        "document": document,
        "emission_date": emission_date,
        "model": model,
        "cst": cst,
        "item_count": len(records),
        "records": records,
        "total_product_value": (
            total_product_value
        ),
        "total_base_icms": (
            total_base_icms
        ),
        "expected_icms_outros": (
            expected_icms_outros
        ),
        "expected_icms_nao_tri": (
            expected_icms_nao_tri
        ),
        "status": status,
        "reason": reason,
    }


def build_icms_groups(
    cigam_records: list[dict],
) -> dict:

    grouped_records = defaultdict(list)

    for cigam_record in cigam_records:
        group_key = build_icms_group_key(
            cigam_record
        )

        grouped_records[
            group_key
        ].append(
            cigam_record
        )

    calculated_groups = {}

    for group_key, records in (
        grouped_records.items()
    ):
        calculated_groups[
            group_key
        ] = calculate_icms_group(
            group_key=group_key,
            records=records,
        )

    return calculated_groups


def print_icms_groups(
    icms_groups: dict,
):

    print()
    print("=" * 100)
    print(
        "GRUPOS CONSOLIDADOS DE ICMS - CIGAM"
    )
    print("=" * 100)

    if not icms_groups:
        print(
            "Nenhum grupo de ICMS encontrado."
        )
        return

    for group in icms_groups.values():
        print()
        print("-" * 100)

        print(
            f"NF: {group['invoice_number']!r} | "
            f"CNPJ: {group['document']!r} | "
            f"MODELO: {group['model']!r} | "
            f"CST: {group['cst']!r}"
        )

        print(
            f"Itens no grupo: "
            f"{group['item_count']}"
        )

        print(
            f"Total VLR_ENTRADA: "
            f"{group['total_product_value']}"
        )

        if group["cst"] == "020":
            print(
                f"Total BASE_ICMS: "
                f"{group['total_base_icms']}"
            )

        print(
            f"ICMS_OUTROS esperado: "
            f"{group['expected_icms_outros']}"
        )

        print(
            f"ICMS_NAO_TRI esperado: "
            f"{group['expected_icms_nao_tri']}"
        )

        print(
            f"Status cálculo: "
            f"{group['status']}"
        )

        print(
            f"Motivo: "
            f"{group['reason']}"
        )

def build_icms_group_field_result(
    field_name: str,
    expected_value: Decimal | None,
    cigam_record: dict,
    group: dict,
) -> dict:

    cigam_raw_value = cigam_record.get(
        field_name
    )

    cigam_value = normalize_icms_group_value(
        cigam_raw_value
    )

    if group["status"] == STATUS_REVISAO:
        return {
            "status": STATUS_REVISAO,
            "field": field_name,
            "expected_value": expected_value,
            "found_value": cigam_value,
            "reason": group["reason"],
        }

    if expected_value is None:
        return {
            "status": STATUS_REVISAO,
            "field": field_name,
            "expected_value": None,
            "found_value": cigam_value,
            "reason": (
                f"Valor esperado de {field_name} "
                "não pôde ser calculado."
            ),
        }

    if cigam_value is None:
        return {
            "status": STATUS_REVISAO,
            "field": field_name,
            "expected_value": expected_value,
            "found_value": None,
            "reason": (
                f"{field_name} do CIGAM "
                "ausente ou inválido."
            ),
        }

    if cigam_value == expected_value:
        return {
            "status": STATUS_CORRETO,
            "field": field_name,
            "expected_value": expected_value,
            "found_value": cigam_value,
            "reason": (
                f"{field_name} do CIGAM de acordo "
                "com o total esperado do grupo."
            ),
        }

    return {
        "status": STATUS_ERRADO,
        "field": field_name,
        "expected_value": expected_value,
        "found_value": cigam_value,
        "reason": (
            f"{field_name} divergente. "
            f"Esperado: {expected_value}. "
            f"Encontrado: {cigam_value}."
        ),
    }


def validate_pair_icms_group_values(
    cigam_record: dict,
    icms_groups: dict,
) -> dict:

    group_key = build_icms_group_key(
        cigam_record
    )

    group = icms_groups.get(
        group_key
    )

    if group is None:
        reason = (
            "Grupo NF + CST do CIGAM "
            "não localizado."
        )

        return {
            "group_key": group_key,
            "group": None,
            "icms_outros": {
                "status": STATUS_REVISAO,
                "field": ICMS_OUTROS_FIELD,
                "expected_value": None,
                "found_value": (
                    normalize_icms_group_value(
                        cigam_record.get(
                            ICMS_OUTROS_FIELD
                        )
                    )
                ),
                "reason": reason,
            },
            "icms_nao_tri": {
                "status": STATUS_REVISAO,
                "field": ICMS_NAO_TRI_FIELD,
                "expected_value": None,
                "found_value": (
                    normalize_icms_group_value(
                        cigam_record.get(
                            ICMS_NAO_TRI_FIELD
                        )
                    )
                ),
                "reason": reason,
            },
        }

    icms_outros_result = (
        build_icms_group_field_result(
            field_name=ICMS_OUTROS_FIELD,
            expected_value=group[
                "expected_icms_outros"
            ],
            cigam_record=cigam_record,
            group=group,
        )
    )

    icms_nao_tri_result = (
        build_icms_group_field_result(
            field_name=ICMS_NAO_TRI_FIELD,
            expected_value=group[
                "expected_icms_nao_tri"
            ],
            cigam_record=cigam_record,
            group=group,
        )
    )

    return {
        "group_key": group_key,
        "group": group,
        "icms_outros": icms_outros_result,
        "icms_nao_tri": icms_nao_tri_result,
    }


def add_icms_group_field_difference(
    result: dict,
    cigam_record: dict,
    differences: list,
    review_differences: list,
) -> None:

    if result["status"] == STATUS_CORRETO:
        return

    field_name = result["field"]

    difference = {
        "field": field_name,
        "rule": (
            RULE_COMPARE
            if result["status"] == STATUS_ERRADO
            else RULE_REVIEW
        ),
        "strategy": "ICMS_GROUP_RULE",
        "description": (
            f"Validação consolidada de "
            f"{field_name} por NF + CST CIGAM"
        ),
        "base_value": (
            result["expected_value"]
        ),
        "cigam_value": cigam_record.get(
            field_name
        ),
        "normalized_base": (
            result["expected_value"]
        ),
        "normalized_cigam": (
            result["found_value"]
        ),
        "expected_value": (
            result["expected_value"]
        ),
        "status": result["status"],
        "reason": result["reason"],
    }

    if result["status"] == STATUS_ERRADO:
        differences.append(
            difference
        )

    else:
        review_differences.append(
            difference
        )


def add_icms_group_validation(
    cigam_record: dict,
    icms_groups: dict,
    differences: list,
    review_differences: list,
) -> dict:

    result = validate_pair_icms_group_values(
        cigam_record=cigam_record,
        icms_groups=icms_groups,
    )

    add_icms_group_field_difference(
        result=result["icms_outros"],
        cigam_record=cigam_record,
        differences=differences,
        review_differences=review_differences,
    )

    add_icms_group_field_difference(
        result=result["icms_nao_tri"],
        cigam_record=cigam_record,
        differences=differences,
        review_differences=review_differences,
    )

    return result

def compare_matched_records(
    matching_results: dict,
    icms_groups: dict,
) -> dict:
    comparisons = []
    divergent = []
    review_pending = []
    without_difference = []

    difference_count_by_field = defaultdict(
        int
    )

    review_count_by_field = defaultdict(
        int
    )

    for match in matching_results["matches"]:
        comparison = compare_pair(
            match=match,
            icms_groups=icms_groups,
        )

        comparisons.append(
            comparison
        )

        if comparison["differences"]:
            divergent.append(
                comparison
            )

            for difference in comparison[
                "differences"
            ]:
                field_name = difference[
                    "field"
                ]

                difference_count_by_field[
                    field_name
                ] += 1

        elif comparison["review_differences"]:
            review_pending.append(
                comparison
            )

        else:
            without_difference.append(
                comparison
            )

        for difference in comparison[
            "review_differences"
        ]:
            field_name = difference[
                "field"
            ]

            review_count_by_field[
                field_name
            ] += 1

    return {
        "comparisons": comparisons,
        "divergent": divergent,
        "review_pending": review_pending,
        "without_difference": (
            without_difference
        ),
        "difference_count_by_field": dict(
            sorted(
                difference_count_by_field.items(),
                key=lambda item: (
                    -item[1],
                    item[0],
                ),
            )
        ),
        "review_count_by_field": dict(
            sorted(
                review_count_by_field.items(),
                key=lambda item: (
                    -item[1],
                    item[0],
                ),
            )
        ),
        "invoice_not_found": matching_results[
            "invoice_not_found"
        ],
        "unresolved": matching_results[
            "unresolved"
        ],
        "unused_base": matching_results[
            "unused_base"
        ],
    }

def print_comparison_example(
    comparison: dict,
):
    print()
    print("-" * 100)

    print(
        f"NF: {comparison['invoice_number']!r} | "
        f"CNPJ: {comparison['document']!r}"
    )

    print(
        f"Linha Base: {comparison['base_row']} | "
        f"Linha CIGAM: {comparison['cigam_row']}"
    )

    print(
        f"Matching: "
        f"{comparison['match_status']} | "
        f"Confiança: "
        f"{comparison['match_confidence']}"
    )

    print(
        f"Quantidade de campos divergentes: "
        f"{comparison['difference_count']}"
    )

    print(
        f"CST XML: "
        f"{comparison['cst_xml']!r} | "
        f"CST CIGAM: "
        f"{comparison['cst_cigam']!r} | "
        f"Esperado: "
        f"{comparison['cst_expected']!r}"
    )

    print(
        f"Status CST: "
        f"{comparison['status_cst']}"
    )

    print(
        f"Motivo CST: "
        f"{comparison['cst_reason']}"
    )

    print(
        f"VLR_ICMS esperado: "
        f"{comparison['vlr_icms_expected']!r} | "
        f"CIGAM: "
        f"{comparison['vlr_icms_cigam']!r}"
    )

    print(
        f"Status VLR_ICMS: "
        f"{comparison['status_vlr_icms']}"
    )

    print(
        f"Motivo VLR_ICMS: "
        f"{comparison['vlr_icms_reason']}"
    )

    print(
        f"ICMS_OUTROS esperado: "
        f"{comparison['icms_outros_expected']!r} | "
        f"CIGAM: "
        f"{comparison['icms_outros_cigam']!r}"
    )

    print(
        f"Status ICMS_OUTROS: "
        f"{comparison['status_icms_outros']}"
    )

    print(
        f"Motivo ICMS_OUTROS: "
        f"{comparison['icms_outros_reason']}"
    )

    print(
        f"ICMS_NAO_TRI esperado: "
        f"{comparison['icms_nao_tri_expected']!r} | "
        f"CIGAM: "
        f"{comparison['icms_nao_tri_cigam']!r}"
    )

    print(
        f"Status ICMS_NAO_TRI: "
        f"{comparison['status_icms_nao_tri']}"
    )

    print(
        f"Motivo ICMS_NAO_TRI: "
        f"{comparison['icms_nao_tri_reason']}"
    )

    for difference in comparison["differences"]:
        print(
            f"  {difference['field']}: "
            f"BASE={difference['base_value']!r} | "
            f"CIGAM={difference['cigam_value']!r}"
        )

        if difference.get("reason"):
            print(
                f"    Motivo: "
                f"{difference['reason']}"
            )

def print_summary(
    comparison_results: dict,
):
    comparisons = comparison_results[
        "comparisons"
    ]

    divergent = comparison_results[
        "divergent"
    ]

    print()
    print("=" * 100)
    print("RESULTADO DA COMPARAÇÃO")
    print("=" * 100)

    print(
        f"Pares associados analisados: "
        f"{len(comparisons)}"
    )

    print(
        f"Pares sem divergência:       "
        f"{len(comparison_results['without_difference'])}"
    )

    print(
        f"Pares somente para revisão:  "
        f"{len(comparison_results['review_pending'])}"
    )

    print(
        f"Pares com divergência:       "
        f"{len(divergent)}"
    )

    print(
        f"Matches não resolvidos:      "
        f"{len(comparison_results['unresolved'])}"
    )

    print(
        f"Notas não encontradas:       "
        f"{len(comparison_results['invoice_not_found'])}"
    )

    print(
        f"Itens Base não utilizados:   "
        f"{len(comparison_results['unused_base'])}"
    )

    print()
    print("-" * 100)
    print("DIVERGÊNCIAS POR CAMPO")
    print("-" * 100)

    difference_counts = comparison_results[
        "difference_count_by_field"
    ]

    if not difference_counts:
        print(
            "Nenhuma divergência encontrada."
        )

    else:
        for field_name, count in (
            difference_counts.items()
        ):
            print(
                f"{field_name:<30} "
                f"{count}"
            )

    print()
    print("-" * 100)
    print("DIFERENÇAS EM REVISÃO POR CAMPO")
    print("-" * 100)

    review_counts = comparison_results[
        "review_count_by_field"
    ]

    if not review_counts:
        print(
            "Nenhuma diferença em revisão."
        )

    else:
        for field_name, count in (
            review_counts.items()
        ):
            print(
                f"{field_name:<30} "
                f"{count}"
            )

    print()
    print("-" * 100)
    print("RESULTADOS DA REGRA FISCAL DE CST")
    print("-" * 100)

    cst_status_counts = defaultdict(int)

    for comparison in comparisons:
        cst_status_counts[
            comparison["status_cst"]
        ] += 1

    for status in (
        STATUS_CORRETO,
        STATUS_ERRADO,
        STATUS_REVISAO,
    ):
        print(
            f"{status:<30} "
            f"{cst_status_counts[status]}"
        )

    print()
    print("=" * 100)
    print("EXEMPLOS DE PARES DIVERGENTES")
    print("=" * 100)

    if not divergent:
        print(
            "Nenhum par divergente."
        )

    else:
        for comparison in divergent[:10]:
            print_comparison_example(
                comparison
            )

def main():
    print(
        "Carregando registros diários do CIGAM..."
    )

    cigam_records, target_date = (
        load_daily_cigam_records()
    )

    print(
        f"Data considerada: "
        f"{target_date.strftime('%d/%m/%Y')}"
    )

    print(
        "Carregando registros relevantes "
        "da Base Fiscal..."
    )

    base_records = (
        load_relevant_base_records(
            cigam_records
        )
    )

    print(
        "Executando matching um-para-um..."
    )

    matching_results = analyze_all_records(
        base_records,
        cigam_records,
    )

    print(
        "Calculando grupos consolidados "
        "de ICMS do CIGAM..."
    )

    icms_groups = build_icms_groups(
        cigam_records
    )

    print_icms_groups(
        icms_groups
    )

    print(
        "Executando comparação dos "
        "registros pareados..."
    )

    comparison_results = (
        compare_matched_records(
            matching_results=matching_results,
            icms_groups=icms_groups,
        )
    )

    print_summary(
        comparison_results
    )


if __name__ == "__main__":
    main()