from __future__ import annotations

import re
import warnings
from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from automations.common import (
    normalize_key as normalize,
    optional_money as money,
    parse_date,
)
from automations.excel_reader import load_workbook_compatible as load_workbook
from automations.cupons_hospedes_config import transaction_codes_by_hotel

ACCOUNT_CHECK_PREFIXES = {
    "MAGNA": {
        "1": "001",  # Restaurante
        "6": "006",  # Frigobar
    },
    # No Charme, a conta do BI/PDV usa o primeiro dígito para identificar
    # o ponto de venda, enquanto o Journal registra esse ponto com 3 dígitos.
    "CHARME": {
        "1": "001",  # Restaurante
        "2": "002",  # Bar da Piscina
        "4": "004",  # Bar da Praia
        "6": "006",  # Frigobar
    },
    "TAIBA": {
        "2": "004",  # Bar da Piscina
        "3": "003",  # Bar das Artes
        "6": "006",  # Frigobar
        "7": "001",  # Restaurante Pau a Pique
        "8": "002",  # Restaurante Cipó
    },
}

STATUS_RECONCILED = "Conciliado"
STATUS_RECONCILED_OTHER_DATE = "Conciliado em data diferente"
STATUS_RECONCILED_VALUE_MISMATCH = "Conciliado com valor divergente"
STATUS_CHECK_WITHOUT_VALUE = "CHECK# localizado sem valor cobrado"
STATUS_VALUE_MISMATCH = "Valor divergente entre BI/PDV e Journal"
STATUS_OUTSIDE_PERIOD = "Data do cupom fora do período do Journal"
STATUS_OTHER_DATE = "CHECK# localizado somente em outra data"
STATUS_MISSING = "Cupom não localizado no Journal"


# Modelos das fontes e do resultado da conciliação de cupons por hóspede.
@dataclass(frozen=True)
class CouponResult:
    company: str
    pdv: str
    issue_date: date
    posting_date: date | None
    document: str
    account: str
    room: str
    guest: str
    document_type: str
    pdv_value: Decimal
    journal_value: Decimal | None
    status: str
    detail: str

    @property
    def difference(self) -> Decimal | None:
        if self.journal_value is not None:
            return self.pdv_value - self.journal_value
        if self.status == STATUS_MISSING:
            return self.pdv_value
        return None

    @property
    def reconciled(self) -> bool:
        return self.status in {STATUS_RECONCILED, STATUS_RECONCILED_OTHER_DATE}

    @property
    def incomplete_period(self) -> bool:
        return self.status == STATUS_OUTSIDE_PERIOD


@dataclass(frozen=True)
class JournalPending:
    check: str
    posting_date: date
    rooms: str
    value: Decimal
    status: str
    detail: str


@dataclass(frozen=True)
class ReconciliationResult:
    company: str
    mapping: str
    journal_start: date
    journal_end: date
    coupons: list[CouponResult]
    files: tuple[str, str]
    journal_pending: tuple[JournalPending, ...] = ()

    @property
    def reconciled(self) -> int:
        return sum(item.reconciled for item in self.coupons)

    @property
    def incomplete(self) -> int:
        return sum(item.incomplete_period for item in self.coupons)

    @property
    def issues(self) -> int:
        return len(self.coupons) - self.reconciled - self.incomplete

    @property
    def total_pdv(self) -> Decimal:
        return sum((item.pdv_value for item in self.coupons), Decimal())

    @property
    def total_journal(self) -> Decimal:
        return sum(
            (item.journal_value or Decimal() for item in self.coupons), Decimal()
        )

    @property
    def total_difference(self) -> Decimal:
        return self.total_pdv - self.total_journal


@dataclass
class _Coupon:
    company: str
    pdv: str
    issue_date: date
    document: str
    account: str
    room: str
    guest: str
    document_type: str
    value: Decimal = Decimal()


@dataclass(frozen=True)
class _JournalRow:
    code: str
    check: str
    posting_date: date
    value: Decimal
    room: str


def decimal_value(value: Any) -> Decimal:
    if value in (None, "", "-"):
        return Decimal()
    text = str(value).strip().replace("R$", "").replace(" ", "")
    if "," in text:
        text = text.replace(".", "").replace(",", ".")
    try:
        return Decimal(text)
    except InvalidOperation:
        return Decimal()


def _contains_exact_total(values: list[Decimal], target: Decimal) -> bool:
    """Verifica se alguma combinação positiva reproduz exatamente o total esperado."""
    target_cents = int((target * 100).quantize(Decimal("1")))
    if target_cents <= 0:
        return False
    reachable = 1
    limit = (1 << (target_cents + 1)) - 1
    for value in values:
        value_cents = int((value * 100).quantize(Decimal("1")))
        if 0 < value_cents <= target_cents:
            reachable = (reachable | (reachable << value_cents)) & limit
            if (reachable >> target_cents) & 1:
                return True
    return False


def _header_map(values: tuple[Any, ...]) -> dict[str, int]:
    result = {}
    for index, value in enumerate(values):
        key = normalize(value)
        if key and key not in result:
            result[key] = index
    return result


# Identifica e lê os relatórios BI/PDV e Journal.
def identify_file(path: Path) -> str:
    if path.suffix.lower() not in {".xlsx", ".xlsm", ".xls", ".xltx", ".xltm"}:
        return "unknown"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        first_headers = _header_map(
            tuple(next(workbook.active.iter_rows(values_only=True)))
        )
        keys = set(first_headers)
        if {
            "EMPRESA",
            "PDV",
            "VALOR",
            "DATADEEMISSAO",
            "NODODOCUMENTO",
            "CONTA",
            "DADOSHOSPEDE",
        }.issubset(keys):
            return "pdv"
        if {
            "TRXCODE",
            "REFERENCE",
            "CASHIERDEBIT",
            "BUSINESSFORMATDATE",
            "ROOM",
        }.issubset(keys):
            return "journal"
        return "unknown"
    finally:
        workbook.close()


def _read_pdv(path: Path) -> dict[tuple[str, str, date, str], _Coupon]:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        rows = workbook.active.iter_rows(values_only=True)
        headers = _header_map(tuple(next(rows)))

        def value(row, name):
            index = headers[name]
            return row[index] if index < len(row) else None

        coupons: dict[tuple[str, str, date, str], _Coupon] = {}
        for row in rows:
            company = str(value(row, "EMPRESA") or "").strip()
            account = re.sub(r"\D", "", str(value(row, "CONTA") or ""))
            issued = parse_date(value(row, "DATADEEMISSAO"))
            document = str(value(row, "NODODOCUMENTO") or "").strip()
            if (
                not company
                or not account
                or not issued
                or not document
                or normalize(company) in {"TOTAL", "FILTROSAPLICADOS"}
            ):
                continue
            guest_data = str(value(row, "DADOSHOSPEDE") or "").strip()
            parts = [part.strip() for part in guest_data.split("/")]
            key = (company, account, issued, document)
            if key not in coupons:
                coupons[key] = _Coupon(
                    company,
                    str(value(row, "PDV") or "").strip(),
                    issued,
                    document,
                    account,
                    parts[0].zfill(4)
                    if parts and parts[0].isdigit()
                    else (parts[0] if parts else ""),
                    parts[1] if len(parts) > 1 else "",
                    str(value(row, "TIPODEDOCUMENTO") or "").strip(),
                )
            coupons[key].value += decimal_value(value(row, "VALOR"))
        for coupon in coupons.values():
            coupon.value = coupon.value.quantize(Decimal("0.01"))
        return coupons
    finally:
        workbook.close()


def _read_journal(path: Path) -> list[_JournalRow]:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        rows = workbook.active.iter_rows(values_only=True)
        headers = _header_map(tuple(next(rows)))

        def value(row, name):
            index = headers[name]
            return row[index] if index < len(row) else None

        result = []
        for row in rows:
            reference = str(value(row, "REFERENCE") or "")
            match = re.search(r"CHECK#\s*(\d+)", reference, re.IGNORECASE)
            posting_date = parse_date(value(row, "BUSINESSFORMATDATE"))
            if not match or not posting_date:
                continue
            code_value = value(row, "TRXCODE")
            code = (
                str(int(code_value))
                if isinstance(code_value, float) and code_value.is_integer()
                else str(code_value or "").strip()
            )
            result.append(
                _JournalRow(
                    code,
                    match.group(1),
                    posting_date,
                    decimal_value(value(row, "CASHIERDEBIT")),
                    str(value(row, "ROOM") or "").strip().zfill(4),
                )
            )
        return result
    finally:
        workbook.close()


def _account_prefixes(company: str) -> dict[str, str]:
    company_name = normalize(company)
    return next(
        (
            mapping
            for hotel, mapping in ACCOUNT_CHECK_PREFIXES.items()
            if hotel in company_name
        ),
        {},
    )


def _match_account(check: str, accounts: set[str], company: str = "") -> str | None:
    if check in accounts:
        return check
    # O Opera pode preencher CHECK# curtos com zeros à esquerda. A comparação
    # numérica torna, por exemplo, 0032 e 32 equivalentes sem confundir 0032
    # com contas longas que apenas terminam em 32.
    normalized_check = check.lstrip("0") or "0"
    zero_padded_matches = [
        account
        for account in accounts
        if account.isdigit() and (account.lstrip("0") or "0") == normalized_check
    ]
    if len(zero_padded_matches) == 1:
        return zero_padded_matches[0]
    # Contas curtas (ex.: 30, 32, 43) não identificam um CHECK por sufixo e
    # podem capturar indevidamente centenas de contas terminadas nesses dígitos.
    # A igualdade exata continua válida pelo teste anterior.
    matches = [
        account for account in accounts if len(account) >= 5 and check.endswith(account)
    ]
    if matches:
        return max(matches, key=len)

    prefixes = _account_prefixes(company)
    if not prefixes or len(check) < 4:
        return None

    transformed_matches = [
        account
        for account in accounts
        if len(account) >= 5
        and prefixes.get(account[0], "") + account[-4:] == check
    ]
    if transformed_matches:
        return transformed_matches[0] if len(transformed_matches) == 1 else None

    # Contas curtas também recebem o prefixo do ponto de venda no Journal:
    # na Magna, por exemplo, a conta 32 pode aparecer como CHECK# 0060032.
    short_transformed_matches = [
        account
        for account in accounts
        if account.isdigit()
        and len(account) < 5
        and any(
            check == prefix + account.zfill(4) for prefix in set(prefixes.values())
        )
    ]
    if len(short_transformed_matches) == 1:
        return short_transformed_matches[0]

    return None


def _resolve_account_for_group(
    check: str,
    posting_date: date,
    values: list[Decimal],
    accounts: set[str],
    company: str,
    coupon_totals: dict[tuple[str, date], Decimal],
) -> str | None:
    """Usa data e valor para resolver contas curtas sem criar falsos positivos."""
    default = _match_account(check, accounts, company)
    if default is not None and (default, posting_date) in coupon_totals:
        return default

    journal_total = sum(values, Decimal()).quantize(Decimal("0.01"))
    contextual = [
        account
        for account in accounts
        if len(account) < 5
        and check.endswith(account)
        and (account, posting_date) in coupon_totals
        and abs(coupon_totals[(account, posting_date)] - journal_total)
        <= Decimal("0.01")
    ]
    return contextual[0] if len(contextual) == 1 else default


def _mapping_matches_company(mapping_name: str, company: str) -> bool:
    """Indica se a parametrização interna pertence à empresa do BI/PDV."""
    mapping = normalize(mapping_name)
    company_name = normalize(company)
    if mapping and mapping in company_name:
        return True
    return (mapping == "WIND" and "CUMBUCO" in company_name) or (
        mapping == "CUMBUCO" and "WIND" in company_name
    )


def _journal_pending(
    groups: dict[tuple[str, date], list[_JournalRow]],
    resolved_accounts: dict[tuple[str, date], str],
    coupon_totals: dict[tuple[str, date], Decimal],
    results: list[CouponResult],
    company: str,
) -> tuple[JournalPending, ...]:
    issue_dates = {day for _, day in coupon_totals}
    first_day, last_day = min(issue_dates), max(issue_dates)
    accounts = {account for account, _ in coupon_totals}
    prefixes = _account_prefixes(company)
    compared_groups = set(coupon_totals)
    compared_groups.update(
        (coupon.account, coupon.posting_date)
        for coupon in results
        if coupon.posting_date is not None
        and coupon.status in {
            STATUS_RECONCILED_OTHER_DATE,
            STATUS_RECONCILED_VALUE_MISMATCH,
        }
    )
    pending = []
    for key, group in sorted(groups.items(), key=lambda pair: (pair[0][1], pair[0][0])):
        check, day = key
        account = resolved_accounts.get(key)
        if (account, day) in compared_groups:
            continue
        total = sum((row.value for row in group), Decimal()).quantize(Decimal("0.01"))
        if total == 0:
            status = "Sem valor líquido no Journal"
            detail = "A soma dos lançamentos do CHECK# na data é zero."
        elif not first_day <= day <= last_day:
            status = "Fora do período do BI/PDV"
            detail = f"Emissões no BI/PDV de {first_day:%d/%m/%Y} a {last_day:%d/%m/%Y}."
        elif account:
            status = "Conta localizada em outra data"
            detail = f"A conta {account} consta no BI/PDV com outra data de emissão."
        else:
            # Um CHECK# pode ter candidatos que o cruzamento atual não resolve.
            has_candidate = any(
                check.lstrip("0") == candidate.lstrip("0")
                or (
                    len(candidate) >= 5
                    and candidate[0] in prefixes
                    and check == prefixes[candidate[0]] + candidate[-4:]
                )
                or (
                    len(candidate) < 5
                    and (
                        any(
                            check == prefix + candidate.zfill(4)
                            for prefix in prefixes.values()
                        )
                        or (
                            check.endswith(candidate)
                            and (candidate, day) in coupon_totals
                            and abs(coupon_totals[(candidate, day)] - total) <= Decimal("0.01")
                        )
                    )
                )
                for candidate in accounts
            )
            if has_candidate:
                status = "Para revisão"
                detail = "Há conta candidata no BI/PDV sem correspondência segura."
            else:
                status = "Não localizado no BI/PDV"
                detail = "Nenhuma conta correspondente ao CHECK# foi localizada."
        rooms = ", ".join(sorted({row.room for row in group if row.room != "0000"}))
        pending.append(JournalPending(check, day, rooms, total, status, detail))
    return tuple(pending)


# Relaciona cupom, check e conta do hóspede e classifica cada ocorrência.
def analyze(paths: list[Path]) -> ReconciliationResult:
    if len(paths) != 2:
        raise ValueError("Selecione o relatório BI/PDV e o Journal do Opera.")
    identified = [(path, identify_file(path)) for path in paths]
    unknown = [path.name for path, kind in identified if kind == "unknown"]
    if unknown:
        raise ValueError(
            f"Arquivo não reconhecido pelo conteúdo: {', '.join(unknown)}."
        )
    grouped = {
        kind: [path for path, current in identified if current == kind]
        for kind in ("pdv", "journal")
    }
    invalid = [kind for kind, items in grouped.items() if len(items) != 1]
    if invalid:
        raise ValueError("Envie exatamente um BI/PDV e um Journal do Opera.")

    pdv = _read_pdv(grouped["pdv"][0])
    journal = _read_journal(grouped["journal"][0])
    mappings = transaction_codes_by_hotel()
    if not pdv or not journal or not mappings:
        raise ValueError("Um dos arquivos não contém registros utilizáveis.")

    companies: dict[str, set[str]] = defaultdict(set)
    for coupon in pdv.values():
        companies[coupon.company].add(coupon.account)
    best: tuple[int, int, str, str] | None = None
    for mapping_name, codes in mappings.items():
        checks = [row.check for row in journal if row.code in codes]
        for company, accounts in companies.items():
            matched = len(
                {_match_account(check, accounts, company) for check in checks} - {None}
            )
            candidate = (
                int(_mapping_matches_company(mapping_name, company)),
                matched,
                mapping_name,
                company,
            )
            if best is None or candidate > best:
                best = candidate
    if not best or best[1] == 0:
        raise ValueError(
            "Não foi encontrada relação entre as contas do BI/PDV e os CHECK# do Journal."
        )
    _, _, mapping_name, company = best
    accounts = companies[company]
    selected_journal = [row for row in journal if row.code in mappings[mapping_name]]
    journal_start = min(row.posting_date for row in selected_journal)
    journal_end = max(row.posting_date for row in selected_journal)
    company_coupons = [item for item in pdv.values() if item.company == company]
    coupon_groups: dict[tuple[str, date], list[_Coupon]] = defaultdict(list)
    coupon_totals: dict[tuple[str, date], Decimal] = defaultdict(Decimal)
    for coupon in company_coupons:
        key = (coupon.account, coupon.issue_date)
        coupon_groups[key].append(coupon)
        coupon_totals[key] += coupon.value

    postings: dict[str, dict[date, Decimal]] = defaultdict(lambda: defaultdict(Decimal))
    positive_postings: dict[str, dict[date, Decimal]] = defaultdict(
        lambda: defaultdict(Decimal)
    )
    positive_posting_values: dict[str, dict[date, list[Decimal]]] = defaultdict(
        lambda: defaultdict(list)
    )
    journal_groups: dict[tuple[str, date], list[_JournalRow]] = defaultdict(list)
    for row in selected_journal:
        journal_groups[(row.check, row.posting_date)].append(row)

    resolved_accounts: dict[tuple[str, date], str] = {}
    for (check, posting_date), group in journal_groups.items():
        account = _resolve_account_for_group(
            check,
            posting_date,
            [row.value for row in group],
            accounts,
            company,
            coupon_totals,
        )
        if account:
            resolved_accounts[(check, posting_date)] = account
            for row in group:
                postings[account][posting_date] += row.value
                if row.value > 0:
                    positive_postings[account][posting_date] += row.value
                    positive_posting_values[account][posting_date].append(row.value)

    # O Journal consolida a cobrança por conta/data. O BI pode dividir essa mesma
    # cobrança em mais de um cupom; por isso a comparação usa o total do grupo.
    results = []
    for coupon in company_coupons:
        coupon_key = (coupon.account, coupon.issue_date)
        expected_total = coupon_totals[coupon_key].quantize(Decimal("0.01"))
        by_date = postings.get(coupon.account, {})
        positive_by_date = positive_postings.get(coupon.account, {})
        positive_values_by_date = positive_posting_values.get(coupon.account, {})
        posting_date = coupon.issue_date if coupon.issue_date in by_date else None
        matched_total: Decimal | None = None

        def exact_total(day: date) -> Decimal | None:
            candidates = (by_date.get(day, Decimal()), positive_by_date.get(day))
            matched = next(
                (
                    value.quantize(Decimal("0.01"))
                    for value in candidates
                    if value is not None
                    and abs(value - expected_total) <= Decimal("0.01")
                ),
                None,
            )
            if matched is not None:
                return matched
            if _contains_exact_total(
                positive_values_by_date.get(day, []), expected_total
            ):
                return expected_total
            return None

        if posting_date is not None:
            matched_total = exact_total(posting_date)
        detail = "Conta e valor localizados no Journal."
        if posting_date is None and by_date:
            exact = [day for day in by_date if exact_total(day) is not None]
            if exact:
                posting_date = min(
                    exact, key=lambda day: (abs((day - coupon.issue_date).days), day)
                )
                matched_total = exact_total(posting_date)
        if posting_date is not None:
            journal_value = by_date[posting_date].quantize(Decimal("0.01"))
            if matched_total is not None:
                group_difference = journal_value - expected_total
                group = coupon_groups[coupon_key]
                is_primary = coupon is group[0]
                if abs(group_difference) > Decimal("0.01"):
                    if len(group) > 1:
                        journal_value = (
                            coupon.value + group_difference
                            if is_primary
                            else coupon.value
                        )
                    status = (
                        STATUS_RECONCILED_VALUE_MISMATCH
                        if is_primary
                        else STATUS_RECONCILED
                    )
                    detail = (
                        f"Conta localizada, mas o total líquido do Journal é "
                        f"{money(by_date[posting_date])} e o total do BI/PDV é "
                        f"{money(expected_total)}."
                        if is_primary
                        else "Divergência reportada em outro cupom da mesma conta e data."
                    )
                else:
                    journal_value = coupon.value if len(group) > 1 else matched_total
                    status = (
                        STATUS_RECONCILED_OTHER_DATE
                        if posting_date != coupon.issue_date
                        else STATUS_RECONCILED
                    )
                if len(group) > 1 and abs(group_difference) <= Decimal("0.01"):
                    detail = (
                        f"Conta conciliada pelo total de {money(expected_total)} "
                        f"de {len(group)} cupons."
                    )
                elif (
                    abs(group_difference) <= Decimal("0.01")
                    and matched_total
                    != by_date[posting_date].quantize(Decimal("0.01"))
                ):
                    detail = "Valor conciliado pelo relançamento positivo no Journal."
                elif posting_date != coupon.issue_date:
                    detail = f"Cobrado no Journal em {posting_date:%d/%m/%Y}."
            elif journal_value == 0 and expected_total != 0:
                status, detail = (
                    STATUS_CHECK_WITHOUT_VALUE,
                    "O CHECK# foi localizado no Journal, mas o valor líquido cobrado é zero.",
                )
            elif abs(expected_total - journal_value) > Decimal("0.01"):
                status, detail = (
                    STATUS_VALUE_MISMATCH,
                    f"Diferença de {money(expected_total - journal_value)} entre o cupom e a conta.",
                )
            elif posting_date != coupon.issue_date:
                status = STATUS_RECONCILED_OTHER_DATE
                detail = f"Cobrado no Journal em {posting_date:%d/%m/%Y}."
            else:
                status = STATUS_RECONCILED
        elif coupon.issue_date < journal_start or coupon.issue_date > journal_end:
            journal_value = None
            status = STATUS_OUTSIDE_PERIOD
            detail = f"O Journal selecionado cobre {journal_start:%d/%m/%Y} a {journal_end:%d/%m/%Y}."
        elif by_date:
            nearest = min(by_date, key=lambda day: abs((day - coupon.issue_date).days))
            journal_value = by_date[nearest].quantize(Decimal("0.01"))
            posting_date = nearest
            status = STATUS_OTHER_DATE
            detail = f"O CHECK# foi localizado em {nearest:%d/%m/%Y}, mas sem correspondência segura de valor."
        else:
            journal_value = None
            status = STATUS_MISSING
            detail = "O cupom consta no BI/PDV, mas nenhum CHECK# correspondente foi localizado no Journal do Opera."
        results.append(
            CouponResult(
                company,
                coupon.pdv,
                coupon.issue_date,
                posting_date,
                coupon.document,
                coupon.account,
                coupon.room,
                coupon.guest,
                coupon.document_type,
                coupon.value,
                journal_value,
                status,
                detail,
            )
        )
    results.sort(
        key=lambda item: (
            item.reconciled,
            item.incomplete_period,
            item.issue_date,
            item.account,
        )
    )
    return ReconciliationResult(
        company,
        mapping_name,
        journal_start,
        journal_end,
        results,
        tuple(path.name for path in paths),
        _journal_pending(
            journal_groups, resolved_accounts, coupon_totals, results, company
        ),
    )


# Exporta detalhes e resumo da conciliação em Excel e PDF.
def save_excel(result: ReconciliationResult, path: Path) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Resumo"
    summary.append(["Indicador", "Resultado"])
    for label, value in (
        ("Hotel", result.company),
        ("Parametrização interna", result.mapping),
        (
            "Período do Journal",
            f"{result.journal_start:%d/%m/%Y} a {result.journal_end:%d/%m/%Y}",
        ),
        ("Cupons analisados", len(result.coupons)),
        ("Conciliados", result.reconciled),
        ("Pendências", result.issues),
        ("Fora do período", result.incomplete),
        ("Valor total BI/PDV", float(result.total_pdv)),
        ("Valor total Journal", float(result.total_journal)),
        ("Diferença total", float(result.total_difference)),
    ):
        summary.append([label, value])
    summary.column_dimensions["A"].width = 34
    summary.column_dimensions["B"].width = 42
    for cell in summary["B"][8:11]:
        cell.number_format = "R$ #,##0.00"

    detail = workbook.create_sheet("Conferencia")
    detail.append(
        [
            "Hotel",
            "Data cupom",
            "Data Journal",
            "PDV",
            "Cupom",
            "Conta/CHECK",
            "Quarto",
            "Hóspede",
            "Valor cupom",
            "Valor Journal",
            "Diferença",
            "Resultado",
            "Explicação",
        ]
    )
    for item in result.coupons:
        detail.append(
            [
                item.company,
                item.issue_date,
                item.posting_date,
                item.pdv,
                item.document,
                item.account,
                item.room,
                item.guest,
                float(item.pdv_value),
                None if item.journal_value is None else float(item.journal_value),
                None if item.difference is None else float(item.difference),
                item.status,
                item.detail,
            ]
        )
    for column in ("B", "C"):
        for cell in detail[column][1:]:
            cell.number_format = "dd/mm/yyyy"
    for column in ("I", "J", "K"):
        for cell in detail[column][1:]:
            cell.number_format = "R$ #,##0.00"
    for column, width in {
        "A": 22,
        "B": 14,
        "C": 14,
        "D": 20,
        "E": 12,
        "F": 16,
        "G": 10,
        "H": 32,
        "I": 16,
        "J": 16,
        "K": 16,
        "L": 28,
        "M": 65,
    }.items():
        detail.column_dimensions[column].width = width
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions

    reverse = workbook.create_sheet("Journal x BI-PDV")
    reverse.append(
        ["CHECK#", "Data Journal", "Quarto", "Valor líquido", "Resultado", "Explicação"]
    )
    for item in result.journal_pending:
        reverse.append(
            [
                item.check,
                item.posting_date,
                item.rooms,
                float(item.value),
                item.status,
                item.detail,
            ]
        )
    for cell in reverse["B"][1:]:
        cell.number_format = "dd/mm/yyyy"
    for cell in reverse["D"][1:]:
        cell.number_format = "R$ #,##0.00"
    for column, width in zip("ABCDEF", (18, 15, 16, 17, 38, 70)):
        reverse.column_dimensions[column].width = width
    reverse.auto_filter.ref = reverse.dimensions
    workbook.save(path)


def save_pdf(result: ReconciliationResult, path: Path) -> None:
    styles = getSampleStyleSheet()
    data = [
        ["Cupons", "Conciliados", "Pendências", "Fora do período", "Valor total"],
        [
            str(len(result.coupons)),
            str(result.reconciled),
            str(result.issues),
            str(result.incomplete),
            money(result.total_pdv),
        ],
    ]
    table = Table(data, colWidths=[35 * mm, 40 * mm, 35 * mm, 45 * mm, 50 * mm])
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#24588A")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ]
        )
    )
    pending = [item for item in result.coupons if not item.reconciled][:30]
    pending_data = [["Data", "Cupom", "Conta", "Hóspede", "Valor", "Resultado"]]
    pending_data.extend(
        [
            [
                item.issue_date.strftime("%d/%m/%Y"),
                item.document,
                item.account,
                item.guest[:28],
                money(item.pdv_value),
                item.status,
            ]
            for item in pending
        ]
    )
    pending_table = Table(
        pending_data,
        colWidths=[25 * mm, 25 * mm, 30 * mm, 65 * mm, 30 * mm, 55 * mm],
        repeatRows=1,
    )
    pending_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#374151")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
            ]
        )
    )
    story = [
        Paragraph("Cupons emitidos x conta do hóspede", styles["Title"]),
        Paragraph(
            f"{result.company} — Journal de {result.journal_start:%d/%m/%Y} a {result.journal_end:%d/%m/%Y}",
            styles["BodyText"],
        ),
        Spacer(1, 5 * mm),
        table,
    ]
    if pending:
        story.extend(
            [
                Spacer(1, 6 * mm),
                Paragraph("Cupons que exigem atenção", styles["Heading2"]),
                pending_table,
            ]
        )
    SimpleDocTemplate(
        str(path), pagesize=landscape(A4), title="Conferência de cupons"
    ).build(story)
