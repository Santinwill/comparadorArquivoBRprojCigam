from dataclasses import dataclass
from typing import Any


STATUS_CORRETO = "CORRETO"
STATUS_ERRADO = "ERRADO"
STATUS_REVISAO = "REVISÃO"


# ============================================================
# CFOPs E TOs UTILIZADAS NAS REGRAS
# ============================================================

CFOPS_CST_000 = {
    "1101",
    "2101",
    "1102",
    "2102",
    "1151",
    "2151",
    "1152",
    "2152",
    "2949",
    "1201",
    "2201",
    "1202",
    "2202",
}

TOS_CST_000 = {
    "2949B",
    "2949F",
    "2949D",
}


CFOPS_CST_020 = {
    "1101",
    "2101",
    "1151",
    "2151",
    "1152",
    "2152",
    "1201",
    "2201",
    "1202",
    "2202",
}


CFOPS_CST_061 = {
    "1653",
    "2653",
    "1407",
    "2407",
}


CFOPS_CSOSN_101 = {
    "1101",
    "2101",
}


# ============================================================
# RESULTADO DA VALIDAÇÃO
# ============================================================

@dataclass(frozen=True)
class IcmsCstValidationResult:
    status: str
    xml_cst: str
    cigam_cst: str
    expected_cigam_cst: str | None
    cfop: str
    to: str
    reason: str


# ============================================================
# NORMALIZAÇÃO
# ============================================================

def normalize_code(value: Any) -> str:
    """
    Normaliza códigos como CST, CSOSN e CFOP.

    Exemplos:
        60     -> "060"
        "60"   -> "060"
        "060"  -> "060"

    Para CFOP:
        1101   -> "1101"
    """
    if value is None:
        return ""

    text = str(value).strip().upper()

    if not text:
        return ""

    if text.endswith(".0"):
        possible_integer = text[:-2]

        if possible_integer.isdigit():
            text = possible_integer

    return text


def normalize_cst(value: Any) -> str:
    """
    Normaliza CST para três posições.

    Exemplos:
        0   -> "000"
        20  -> "020"
        60  -> "060"
        90  -> "090"
    """
    text = normalize_code(value)

    if not text:
        return ""

    if text.isdigit():
        return text.zfill(3)

    return text


def normalize_csosn(value: Any) -> str:
    """
    Normaliza CSOSN.

    Exemplos:
        101 -> "101"
        102 -> "102"
    """
    text = normalize_code(value)

    if not text:
        return ""

    if text.startswith("CSOSN"):
        text = text.replace("CSOSN", "").strip()

    if text.isdigit():
        return text.zfill(3)

    return text


def normalize_cfop(value: Any) -> str:
    """
    Normaliza CFOP.

    Exemplos:
        1101     -> "1101"
        "1101"   -> "1101"
        "1101.0" -> "1101"
    """
    return normalize_code(value)


def normalize_to(value: Any) -> str:
    """
    Normaliza TO.

    Exemplos:
        "2949b" -> "2949B"
        "2949F" -> "2949F"
    """
    return normalize_code(value)


# ============================================================
# RESULTADOS AUXILIARES
# ============================================================

def build_review_result(
    xml_cst: str,
    cigam_cst: str,
    cfop: str,
    to: str,
    reason: str,
) -> IcmsCstValidationResult:
    return IcmsCstValidationResult(
        status=STATUS_REVISAO,
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst=None,
        cfop=cfop,
        to=to,
        reason=reason,
    )


def build_validation_result(
    xml_cst: str,
    cigam_cst: str,
    expected_cigam_cst: str,
    cfop: str,
    to: str,
) -> IcmsCstValidationResult:
    if not cigam_cst:
        return IcmsCstValidationResult(
            status=STATUS_REVISAO,
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst=expected_cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CST do CIGAM ausente. "
                f"Esperado: {expected_cigam_cst}."
            ),
        )

    if cigam_cst == expected_cigam_cst:
        return IcmsCstValidationResult(
            status=STATUS_CORRETO,
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst=expected_cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CST do CIGAM de acordo com "
                "a regra fiscal."
            ),
        )

    return IcmsCstValidationResult(
        status=STATUS_ERRADO,
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst=expected_cigam_cst,
        cfop=cfop,
        to=to,
        reason=(
            "CST do CIGAM divergente. "
            f"Esperado: {expected_cigam_cst}. "
            f"Encontrado: {cigam_cst}."
        ),
    )


# ============================================================
# CST 000
# ============================================================

def validate_cst_000(
    cigam_cst: str,
    cfop: str,
    to: str,
) -> IcmsCstValidationResult:
    xml_cst = "000"

    if cigam_cst == "000":
        return build_validation_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst="000",
            cfop=cfop,
            to=to,
        )

    if not cfop and not to:
        return build_review_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CFOP e TO ausentes para "
                "validação do CST 000."
            ),
        )

    if (
        cfop in CFOPS_CST_000
        or to in TOS_CST_000
    ):
        expected_cst = "000"

    else:
        expected_cst = "090"

    return build_validation_result(
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst=expected_cst,
        cfop=cfop,
        to=to,
    )


# ============================================================
# CST 020
# ============================================================

def validate_cst_020(
    cigam_cst: str,
    cfop: str,
    to: str,
) -> IcmsCstValidationResult:
    xml_cst = "020"

    if cigam_cst == "020":
        return build_validation_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst="020",
            cfop=cfop,
            to=to,
        )

    if not cfop:
        return build_review_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CFOP ausente para "
                "validação do CST 020."
            ),
        )

    if cfop in CFOPS_CST_020:
        expected_cst = "020"
    else:
        expected_cst = "090"

    return build_validation_result(
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst=expected_cst,
        cfop=cfop,
        to=to,
    )


# ============================================================
# CST 061
# ============================================================

def validate_cst_061(
    cigam_cst: str,
    cfop: str,
    to: str,
) -> IcmsCstValidationResult:
    xml_cst = "061"

    if not cfop:
        return build_review_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CFOP ausente para "
                "validação do CST 061."
            ),
        )

    if cfop not in CFOPS_CST_061:
        return IcmsCstValidationResult(
            status=STATUS_ERRADO,
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst="060",
            cfop=cfop,
            to=to,
            reason=(
                f"CFOP {cfop} não permitido "
                "para a conversão CST 061 -> 060."
            ),
        )

    return build_validation_result(
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst="060",
        cfop=cfop,
        to=to,
    )


# ============================================================
# CSOSN 101
# ============================================================

def validate_csosn_101(
    cigam_cst: str,
    cfop: str,
    to: str,
) -> IcmsCstValidationResult:
    xml_cst = "101"

    if not cfop:
        return build_review_result(
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            cfop=cfop,
            to=to,
            reason=(
                "CFOP ausente para "
                "validação do CSOSN 101."
            ),
        )

    if cfop not in CFOPS_CSOSN_101:
        return IcmsCstValidationResult(
            status=STATUS_ERRADO,
            xml_cst=xml_cst,
            cigam_cst=cigam_cst,
            expected_cigam_cst="000",
            cfop=cfop,
            to=to,
            reason=(
                f"CFOP {cfop} não permitido "
                "para a conversão "
                "CSOSN 101 -> CST 000."
            ),
        )

    return build_validation_result(
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        expected_cigam_cst="000",
        cfop=cfop,
        to=to,
    )


# ============================================================
# VALIDAÇÃO PRINCIPAL
# ============================================================

def validate_icms_cst(
    xml_cst: Any,
    cigam_cst: Any,
    cfop: Any = None,
    to: Any = None,
    is_csosn: bool = False,
) -> IcmsCstValidationResult:
    """
    Valida CST/CSOSN do XML contra o CST registrado no CIGAM.

    Retorna:
        CORRETO
        ERRADO
        REVISÃO

    A função não altera os registros recebidos.
    """

    normalized_cigam_cst = normalize_cst(
        cigam_cst
    )

    normalized_cfop = normalize_cfop(
        cfop
    )

    normalized_to = normalize_to(
        to
    )

    if is_csosn:
        normalized_xml_cst = normalize_csosn(
            xml_cst
        )
    else:
        normalized_xml_cst = normalize_cst(
            xml_cst
        )

    if not normalized_xml_cst:
        return build_review_result(
            xml_cst="",
            cigam_cst=normalized_cigam_cst,
            cfop=normalized_cfop,
            to=normalized_to,
            reason=(
                "CST/CSOSN do XML ausente."
            ),
        )

    # --------------------------------------------------------
    # CST 000
    # --------------------------------------------------------

    if (
        not is_csosn
        and normalized_xml_cst == "000"
    ):
        return validate_cst_000(
            cigam_cst=normalized_cigam_cst,
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # CST 020
    # --------------------------------------------------------

    if (
        not is_csosn
        and normalized_xml_cst == "020"
    ):
        return validate_cst_020(
            cigam_cst=normalized_cigam_cst,
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # CSTs QUE PERMANECEM IGUAIS PARA QUALQUER CFOP
    # --------------------------------------------------------

    if (
        not is_csosn
        and normalized_xml_cst in {
            "040",
            "041",
            "051",
            "054",
            "060",
            "090",
        }
    ):
        return build_validation_result(
            xml_cst=normalized_xml_cst,
            cigam_cst=normalized_cigam_cst,
            expected_cigam_cst=normalized_xml_cst,
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # CST 061 -> 060
    # --------------------------------------------------------

    if (
        not is_csosn
        and normalized_xml_cst == "061"
    ):
        return validate_cst_061(
            cigam_cst=normalized_cigam_cst,
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # CSOSN 101 -> CST 000
    # --------------------------------------------------------

    if (
        is_csosn
        and normalized_xml_cst == "101"
    ):
        return validate_csosn_101(
            cigam_cst=normalized_cigam_cst,
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # CSOSN 102 -> CST 090
    # --------------------------------------------------------

    if (
        is_csosn
        and normalized_xml_cst == "102"
    ):
        return build_validation_result(
            xml_cst=normalized_xml_cst,
            cigam_cst=normalized_cigam_cst,
            expected_cigam_cst="090",
            cfop=normalized_cfop,
            to=normalized_to,
        )

    # --------------------------------------------------------
    # SEM REGRA CADASTRADA
    # --------------------------------------------------------

    return build_review_result(
        xml_cst=normalized_xml_cst,
        cigam_cst=normalized_cigam_cst,
        cfop=normalized_cfop,
        to=normalized_to,
        reason=(
            "CST/CSOSN sem regra fiscal cadastrada."
        ),
    )


# ============================================================
# TESTES MANUAIS
# ============================================================

def print_test(
    title: str,
    xml_cst: Any,
    cigam_cst: Any,
    cfop: Any = None,
    to: Any = None,
    is_csosn: bool = False,
):
    result = validate_icms_cst(
        xml_cst=xml_cst,
        cigam_cst=cigam_cst,
        cfop=cfop,
        to=to,
        is_csosn=is_csosn,
    )

    print()
    print("-" * 80)
    print(title)
    print("-" * 80)
    print(f"XML:       {result.xml_cst}")
    print(f"CIGAM:     {result.cigam_cst}")
    print(f"CFOP:      {result.cfop}")
    print(f"TO:        {result.to}")
    print(
        f"ESPERADO:  "
        f"{result.expected_cigam_cst}"
    )
    print(f"STATUS:    {result.status}")
    print(f"MOTIVO:    {result.reason}")


def main():
    print()
    print("=" * 80)
    print("TESTES DAS REGRAS DE CST / CSOSN DO ICMS")
    print("=" * 80)

    print_test(
        title="CST 000 / CFOP especial / correto",
        xml_cst="000",
        cigam_cst="000",
        cfop="1101",
    )

    print_test(
        title="CST 000 / CFOP geral / correto",
        xml_cst="000",
        cigam_cst="090",
        cfop="1556",
    )

    print_test(
        title="CST 000 / TO especial",
        xml_cst="000",
        cigam_cst="000",
        cfop="1556",
        to="2949B",
    )

    print_test(
        title="CST 020 / CFOP permitido",
        xml_cst="020",
        cigam_cst="020",
        cfop="1101",
    )

    print_test(
        title="CST 020 / CFOP não permitido",
        xml_cst="020",
        cigam_cst="020",
        cfop="1556",
    )

    print_test(
        title="CST 061 / conversão correta",
        xml_cst="061",
        cigam_cst="060",
        cfop="1653",
    )

    print_test(
        title="CST 061 / CFOP não permitido",
        xml_cst="061",
        cigam_cst="060",
        cfop="1101",
    )

    print_test(
        title="CSOSN 101 / conversão correta",
        xml_cst="101",
        cigam_cst="000",
        cfop="1101",
        is_csosn=True,
    )

    print_test(
        title="CSOSN 101 / CFOP não permitido",
        xml_cst="101",
        cigam_cst="000",
        cfop="1102",
        is_csosn=True,
    )

    print_test(
        title="CSOSN 102 / conversão correta",
        xml_cst="102",
        cigam_cst="090",
        cfop="1556",
        is_csosn=True,
    )

    print_test(
        title="CST sem regra",
        xml_cst="050",
        cigam_cst="050",
        cfop="1101",
    )

    print_test(
        title="CST 020 / CFOP ausente",
        xml_cst="020",
        cigam_cst="020",
    )

    print()
    print("=" * 80)
    print("TESTES DAS NOVAS REGRAS CONFIRMADAS")
    print("=" * 80)

    print_test(
        title="TESTE 1: XML 000, CIGAM 000, CFOP 6352 -> CORRETO prioridade igualdade",
        xml_cst="000",
        cigam_cst="000",
        cfop="6352",
    )

    print_test(
        title="TESTE 2: XML 000, CIGAM 090, CFOP 6352 -> CORRETO esperado 090",
        xml_cst="000",
        cigam_cst="090",
        cfop="6352",
    )

    print_test(
        title="TESTE 3: XML 000, CIGAM 090, CFOP 1101 -> ERRADO esperado 000",
        xml_cst="000",
        cigam_cst="090",
        cfop="1101",
    )

    print_test(
        title="TESTE 4: XML 020, CIGAM 020, CFOP 5102 -> CORRETO prioridade igualdade",
        xml_cst="020",
        cigam_cst="020",
        cfop="5102",
    )

    print_test(
        title="TESTE 5: XML 020, CIGAM 090, CFOP 5102 -> CORRETO esperado 090",
        xml_cst="020",
        cigam_cst="090",
        cfop="5102",
    )

    print_test(
        title="TESTE 6: XML 020, CIGAM 090, CFOP 1101 -> ERRADO esperado 020",
        xml_cst="020",
        cigam_cst="090",
        cfop="1101",
    )

    print_test(
        title="TESTE 7: XML 020, CIGAM 020, CFOP ausente -> CORRETO prioridade igualdade",
        xml_cst="020",
        cigam_cst="020",
    )


if __name__ == "__main__":
    main()