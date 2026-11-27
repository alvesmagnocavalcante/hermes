from __future__ import annotations

import asyncio
import base64
import logging
import math
import os
import sqlite3
import tempfile
import time
from decimal import Decimal
from pathlib import Path
from typing import Any

import flet as ft

from automations.download_danfe import (
    DanfeProgress,
    DanfeResult,
    download_batch,
    download_individual,
    normalize_access_key,
)
from automations.lancamento_folha_pagamento import NON_ACCOUNTING_EVENTS
from automations.payroll_event_settings import (
    configured_event_settings,
    configured_exclusions,
    remove_event_mapping,
    save_event_mapping,
    set_event_exclusion,
)
from hermes_ui.auth import (
    LOGIN_ATTEMPT_LIMITER,
    AuthenticationConfigurationError,
    verify_credentials,
)
from hermes_ui.presentation import normalized, status_kind
from hermes_ui.registry import (
    SPECS,
    SOURCE_TABS_AUTOMATIONS,
    AutomationSpec,
    format_value,
    record_status,
    record_value,
    result_details,
    searchable,
)
from hermes_ui.runtime import DANFE_JOB_LIMITER, JOB_LIMITER, validate_upload
from hermes_ui.telemetry import (
    authentication_event,
    automation_event,
    export_event,
)
from hermes_ui.theme import (
    BLUE,
    BORDER,
    CARD,
    FOOTER_BACKGROUND,
    GREEN,
    MUTED,
    PAGE_BACKGROUND,
    PROGRESS_BACKGROUND,
    RED,
    SELECTED_BACKGROUND,
    SELECTED_FOREGROUND,
    SIDEBAR_BACKGROUND,
    SURFACE,
    TEXT,
    YELLOW,
    configure_page_appearance,
    next_theme_mode,
)
ROOT_DIR = Path(__file__).resolve().parent.parent
ASSETS_DIR = Path(os.environ.get("FLET_ASSETS_DIR", ROOT_DIR / "assets")).resolve()
CARMEL_ICON_PATH = ASSETS_DIR / "brand" / "carmel_icone.png"
CARMEL_ICON_WHITE_PATH = ASSETS_DIR / "brand" / "carmel_icone_branco.png"
CARMEL_WORDMARK_PATH = ASSETS_DIR / "brand" / "carmel_hoteis.png"
LOGO_SOURCE = "data:image/png;base64," + base64.b64encode(
    CARMEL_ICON_PATH.read_bytes()
).decode("ascii")
CARMEL_ICON_WHITE_SOURCE = "data:image/png;base64," + base64.b64encode(
    CARMEL_ICON_WHITE_PATH.read_bytes()
).decode("ascii")
CARMEL_WORDMARK_SOURCE = "data:image/png;base64," + base64.b64encode(
    CARMEL_WORDMARK_PATH.read_bytes()
).decode("ascii")
WINDOW_ICON_PATH = CARMEL_ICON_PATH
LOGGER = logging.getLogger("hermes")
HTPASSWD_PATH = Path(
    os.environ.get("HERMES_HTPASSWD_PATH", ROOT_DIR / "nginx" / ".htpasswd")
).resolve()
AUTHENTICATED_KEY = "hermes_authenticated"


class AutomationView:
    MIN_PAGE_SIZE = 10

    def __init__(self, page: ft.Page, spec: AutomationSpec, set_status):
        self.page = page
        self.spec = spec
        self.set_status = set_status
        self.result: Any = None
        self.records: list[Any] = []
        self.source_paths: tuple[Path, ...] = ()
        self.source_payloads: tuple[tuple[str, bytes], ...] = ()
        self.current_page = 0
        self.search = ft.TextField(
            label="Buscar nos resultados",
            prefix_icon=ft.Icons.SEARCH,
            dense=True,
            expand=True,
            on_change=self._filter_changed,
        )
        self.status_filter = ft.Dropdown(
            value="Todos",
            label="Exibir",
            width=170,
            dense=True,
            options=(
                [
                    ft.DropdownOption(key="Pendências", text="De/para incompleto"),
                    ft.DropdownOption(key="Conciliados", text="Prontos para importar"),
                    ft.DropdownOption(key="Todos", text="Todos"),
                ]
                if spec.key == "folha"
                else [
                    ft.DropdownOption(key=value, text=value)
                    for value in (
                        ("Em atraso", "Alerta", "Em dia", "Todos")
                        if spec.key == "entrada"
                        else ("Pendências", "Conciliados", "Todos")
                    )
                ]
            ),
            on_select=self._filter_changed,
        )
        self.hotel = ft.Dropdown(
            value="Cumbuco",
            label="Hotel",
            width=150,
            dense=True,
            visible=spec.hotel_option,
            on_select=self._hotel_changed,
            options=[
                ft.DropdownOption(key=value, text=value)
                for value in ("Cumbuco", "Magna", "Taiba", "Charme")
            ],
        )
        self.selected_hotel = "Cumbuco"
        self.output_format = ft.Dropdown(
            value=spec.formats[0],
            label="Formato",
            width=130,
            dense=True,
            options=[
                ft.DropdownOption(key=value, text=value) for value in spec.formats
            ],
        )
        self.select_button = ft.FilledButton(
            "Arquivos",
            icon=ft.Icons.UPLOAD_FILE,
            bgcolor=BLUE,
            color=ft.Colors.ON_PRIMARY,
            on_click=self._select_files,
        )
        self.export_button = ft.Button(
            "Exportar",
            icon=ft.Icons.DOWNLOAD,
            color=BLUE,
            disabled=True,
            on_click=self._export,
        )
        self.details_button = ft.Button(
            "Resumo",
            icon=ft.Icons.SUMMARIZE_OUTLINED,
            color=MUTED,
            visible=False,
            on_click=self._show_summary,
        )
        self.file_summary = ft.Text("Arquivos necessários", weight=ft.FontWeight.W_600)
        self.file_hint = ft.Text(self._file_guidance(), color=MUTED, size=11)
        self.file_info = ft.Container(
            content=ft.Row(
                [
                    ft.Container(
                        ft.Icon(ft.Icons.FOLDER_OPEN, color=BLUE, size=18),
                        bgcolor=SELECTED_BACKGROUND,
                        border_radius=8,
                        padding=6,
                    ),
                    ft.Column([self.file_summary, self.file_hint], spacing=2),
                ],
                spacing=10,
            ),
            bgcolor=SURFACE,
            border=ft.Border.all(1, BORDER),
            border_radius=10,
            padding=6,
        )
        self.card_titles = [
            ft.Text(value, color=MUTED, size=12)
            for value in ("Registros", "Conciliados", "Pendências", "Informativos")
        ]
        self.card_values = [
            ft.Text("—", size=18, weight=ft.FontWeight.BOLD) for _ in range(4)
        ]
        self.quality_title = ft.Text("Qualidade", color=MUTED, size=12)
        self.quality_value = ft.Text("0%", size=18, weight=ft.FontWeight.BOLD)
        self.table_host = ft.Container(expand=True)
        self.page_text = ft.Text("Página 0 de 0", color=MUTED)
        self.previous = ft.IconButton(
            ft.Icons.CHEVRON_LEFT,
            tooltip="Página anterior",
            disabled=True,
            on_click=self._previous,
        )
        self.next = ft.IconButton(
            ft.Icons.CHEVRON_RIGHT,
            tooltip="Próxima página",
            disabled=True,
            on_click=self._next,
        )
        self.details = ft.Column(spacing=3)
        self.control = self._build()
        self._render_table()

    def _build(self) -> ft.Control:
        self.metrics = ft.Row(
            [
                self._metric_card(
                    self.card_titles[index], self.card_values[index], color
                )
                for index, color in enumerate((BLUE, GREEN, RED, YELLOW))
            ]
            + [self._metric_card(self.quality_title, self.quality_value, GREEN)],
            spacing=8,
            visible=False,
        )
        actions = ft.Row(
            [
                self.select_button,
                self.hotel,
                self.output_format,
                self.export_button,
                self.details_button,
                ft.Button(
                    "Eventos da folha",
                    visible=self.spec.key == "folha",
                    on_click=self._show_payroll_event_settings,
                ),
                ft.Button("Limpar", icon=ft.Icons.DELETE_OUTLINE, on_click=self._clear),
            ],
            spacing=6,
        )
        header = ft.Row(
            [
                ft.Column(
                    [
                        ft.Text(
                            "CARMEL HOTÉIS  •  HERMES",
                            size=10,
                            color=BLUE,
                            weight=ft.FontWeight.W_600,
                            style=ft.TextStyle(letter_spacing=1.6),
                        ),
                        ft.Text(self.spec.name, size=26, weight=ft.FontWeight.W_600),
                        ft.Text(self.spec.description, color=MUTED, size=12),
                    ],
                    spacing=2,
                    expand=True,
                ),
                actions,
            ],
            spacing=12,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        filters = ft.Row(
            [self.status_filter, self.search, self.previous, self.page_text, self.next],
            spacing=6,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        return ft.Container(
            bgcolor=SURFACE,
            border=ft.Border.all(1, BORDER),
            border_radius=22,
            padding=18,
            expand=True,
            content=ft.Column(
                [
                    header,
                    self.file_info,
                    self.metrics,
                    filters,
                    self.table_host,
                ],
                spacing=8,
                expand=True,
            ),
        )

    @staticmethod
    def _metric_card(name: ft.Text, value: ft.Text, color: str) -> ft.Container:
        return ft.Container(
            content=ft.Column([name, value], spacing=5),
            bgcolor=CARD,
            border=ft.Border(
                left=ft.BorderSide(4, color),
                top=ft.BorderSide(1, BORDER),
                right=ft.BorderSide(1, BORDER),
                bottom=ft.BorderSide(1, BORDER),
            ),
            border_radius=14,
            padding=8,
            height=58,
            expand=1,
        )

    def _file_guidance(self) -> str:
        return {
            "receita": "Selecione 2 arquivos: Razão Analítico da Contabilidade e Journal de Receita do Opera.",
            "diarias": "Selecione 2 arquivos: planilha de Códigos de Transação e Journal de Receita do Opera.",
            "folha": "Hotéis: sem férias, selecione 7 arquivos; com férias, 8. Envie folha, INSS, FGTS, provisões e líquido mensal. No Wind e Charme, o líquido intermitente é opcional. Para a CM, inclua também o contracheque PDF. Com férias, o IRRF é opcional.",
            "cupons_hospede": "Selecione 2 arquivos: relatório BI/PDV e Journal do Opera. A correspondência de transações já está configurada no HERMES.",
            "rps": "Selecione 3 arquivos: encerramentos do Opera (XML), relatório Fiscal do CMFlex e relatório da Prefeitura.",
            "debito": "Selecione uma ou mais planilhas do Relatório de Notas de Débito.",
            "entrada": "Selecione 2 arquivos: Manifesto de Notas completo e Detalhe das Notas Recebidas já lançadas.",
            "cupons": "Selecione 3 arquivos: relatório do Simphony, relatório Fiscal do CMFlex e consulta da SEFAZ.",
            "servicos": "Selecione 5 arquivos: CAP, Portal Nacional, Prefeitura, ISS e BPM referentes ao mesmo hotel e período.",
            "receber": "Selecione 6 arquivos: balancete de clientes, posição por cliente, borderô, razão de notas a faturar, agregados e razão de comissões.",
            "pagar": "Selecione 8 arquivos: balancetes de fornecedores e adiantamentos, posições financeiras, alteradores IRRF/CSRF/ISS e razão dos impostos. Não é necessário renomear.",
            "custos": "Selecione 4 arquivos: documentos por tipo de desembolso, razão de entradas, inventário e razão de estoques.",
        }[self.spec.key]

    def _hotel_changed(self, event) -> None:
        selected = str(event.control.value or "Cumbuco")
        if selected == self.selected_hotel:
            return
        self.selected_hotel = selected
        self.hotel.value = selected
        if self.result is not None:
            self._clear()

    async def _select_files(self, _event=None) -> None:
        picker = ft.FilePicker()
        files = await picker.pick_files(
            dialog_title=f"Arquivos — {self.spec.name}",
            allow_multiple=True,
            file_type=ft.FilePickerFileType.CUSTOM,
            allowed_extensions=list(self.spec.extensions),
            # Browsers do not expose the user's local file path. In web mode,
            # Flet must return the contents so they can be processed server-side.
            with_data=self.page.web,
            cancel_upload_on_window_blur=False,
        )
        if not files:
            return
        self.select_button.disabled = True
        self.export_button.disabled = True
        self.source_paths = ()
        self.source_payloads = ()
        started_at = time.monotonic()
        self.page.update()
        try:
            total_size = validate_upload(files, self.page.web)
            self.set_status("Aguardando capacidade de processamento...", None)
            self.page.update()
            async with JOB_LIMITER:
                self.set_status("Processando arquivos...", None)
                self.page.update()
                if self.page.web:
                    with tempfile.TemporaryDirectory(
                        prefix="hermes_upload_"
                    ) as temp_dir:
                        paths = self._save_web_files(files, Path(temp_dir))
                        self.result = await asyncio.to_thread(
                            self.spec.analyze, paths, self.selected_hotel
                        )
                        if self.spec.key in SOURCE_TABS_AUTOMATIONS:
                            self.source_payloads = tuple(
                                (path.name, path.read_bytes()) for path in paths
                            )
                else:
                    paths = [Path(file.path) for file in files if file.path]
                    self.result = await asyncio.to_thread(
                        self.spec.analyze, paths, self.selected_hotel
                    )
                    if self.spec.key in SOURCE_TABS_AUTOMATIONS:
                        self.source_paths = tuple(paths)
            self.records = self.spec.rows(self.result)
        except Exception as error:
            LOGGER.exception("Falha na automação %s", self.spec.key)
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel=self.selected_hotel if self.spec.hotel_option else "Não se aplica",
                success=False,
                file_count=len(files),
                duration_seconds=time.monotonic() - started_at,
                execution_mode="web" if self.page.web else "desktop",
                error_type=type(error).__name__,
                error=error,
            )
            self._show_error(error)
            self.set_status("Falha no processamento", 0)
        else:
            duration = time.monotonic() - started_at
            kinds = [status_kind(record_status(record)) for record in self.records]
            reconciled = kinds.count("ok")
            informational = kinds.count("info")
            pending = len(kinds) - reconciled - informational
            if self.spec.key == "folha":
                reconciled = self.result.ready
                pending = len(self.records) - self.result.ready
                informational = self.result.ignored_rows + self.result.excluded_rows
            LOGGER.info(
                "Automação concluída: key=%s files=%d bytes=%d records=%d duration=%.3fs",
                self.spec.key,
                len(files),
                total_size,
                len(self.records),
                duration,
            )
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel=self.selected_hotel if self.spec.hotel_option else "Não se aplica",
                success=True,
                file_count=len(files),
                total_bytes=total_size,
                record_count=len(self.records),
                reconciled_count=reconciled,
                pending_count=pending,
                informational_count=informational,
                duration_seconds=duration,
                execution_mode="web" if self.page.web else "desktop",
            )
            self.current_page = 0
            self.export_button.disabled = False
            names = "\n".join(path.name for path in paths)
            self.file_summary.value = (
                f"{len(paths)} arquivo(s) reconhecido(s) com sucesso"
            )
            self.file_summary.tooltip = names
            self._show_result_details()
            if self.spec.key == "folha" and (
                self.result.unparameterized_events
                or self.result.liquid_status != "Conciliado"
            ):
                self._show_payroll_warnings()
            self.file_info.visible = False
            self.metrics.visible = True
            self.details_button.visible = True
            self.set_status("Conferência concluída", 1)
            self._update_metrics()
            self._render_table()
        finally:
            self.select_button.disabled = False
            self.page.update()

    @staticmethod
    def _save_web_files(files: list[ft.FilePickerFile], directory: Path) -> list[Path]:
        paths: list[Path] = []
        used_names: set[str] = set()
        for index, selected in enumerate(files, start=1):
            if selected.bytes is None:
                raise ValueError(
                    f"O navegador não enviou o conteúdo de {selected.name}."
                )

            original = Path(selected.name).name or f"arquivo_{index}"
            candidate = original
            suffix = Path(original).suffix
            stem = Path(original).stem
            duplicate = 2
            while candidate.casefold() in used_names:
                candidate = f"{stem}_{duplicate}{suffix}"
                duplicate += 1

            used_names.add(candidate.casefold())
            path = directory / candidate
            path.write_bytes(selected.bytes)
            paths.append(path)
        return paths

    async def _export(self, _event=None) -> None:
        if self.result is None:
            return
        extension = {"Excel": "xlsx", "PDF": "pdf", "CSV": "csv"}[
            self.output_format.value
        ]
        file_name = self.spec.output_filename(
            self.result,
            self.selected_hotel,
            self.output_format.value,
        )
        picker = ft.FilePicker()
        self.export_button.disabled = True
        started_at = time.monotonic()
        self.set_status("Aguardando capacidade para exportar...", None)
        self.page.update()
        try:
            async with JOB_LIMITER:
                self.set_status("Exportando resultado...", None)
                self.page.update()
                if self.page.web:
                    with tempfile.TemporaryDirectory(
                        prefix="hermes_export_"
                    ) as temp_dir:
                        export_dir = Path(temp_dir)
                        path = export_dir / file_name
                        source_dir = export_dir / "fontes"
                        source_dir.mkdir()
                        source_paths = []
                        for name, payload in self.source_payloads:
                            source_path = source_dir / name
                            source_path.write_bytes(payload)
                            source_paths.append(source_path)
                        await asyncio.to_thread(
                            self.spec.export,
                            self.result,
                            path,
                            self.output_format.value,
                            tuple(source_paths),
                        )
                        content = await asyncio.to_thread(path.read_bytes)
                    await picker.save_file(
                        dialog_title="Baixar resultado",
                        file_name=file_name,
                        file_type=ft.FilePickerFileType.CUSTOM,
                        allowed_extensions=[extension],
                        src_bytes=content,
                    )
                else:
                    output = await picker.save_file(
                        dialog_title="Exportar resultado",
                        file_name=file_name,
                        file_type=ft.FilePickerFileType.CUSTOM,
                        allowed_extensions=[extension],
                    )
                    if not output:
                        return
                    path = Path(output)
                    if path.suffix.lower() != f".{extension}":
                        path = path.with_suffix(f".{extension}")
                    await asyncio.to_thread(
                        self.spec.export,
                        self.result,
                        path,
                        self.output_format.value,
                        self.source_paths,
                    )
        except Exception as error:
            LOGGER.exception("Falha na exportação %s", self.spec.key)
            export_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel=self.selected_hotel if self.spec.hotel_option else "Não se aplica",
                output_format=self.output_format.value,
                success=False,
                duration_seconds=time.monotonic() - started_at,
                error_type=type(error).__name__,
                error=error,
            )
            self._show_error(error)
            self.set_status("Falha na exportação", 0)
        else:
            duration = time.monotonic() - started_at
            LOGGER.info(
                "Exportação concluída: key=%s format=%s duration=%.3fs",
                self.spec.key,
                self.output_format.value,
                duration,
            )
            export_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel=self.selected_hotel if self.spec.hotel_option else "Não se aplica",
                output_format=self.output_format.value,
                success=True,
                duration_seconds=duration,
            )
            action = "baixado" if self.page.web else "exportado"
            self.set_status(f"Resultado {action}: {file_name}", 1)
            self.page.show_dialog(
                ft.SnackBar(
                    f"Resultado {action} com sucesso.",
                    bgcolor=GREEN,
                    show_close_icon=True,
                )
            )
        finally:
            self.export_button.disabled = False
            self.page.update()

    def _filtered(self) -> list[Any]:
        query = self.search.value.strip().casefold()
        selected = self.status_filter.value
        records = []
        for record in self.records:
            status = record_status(record)
            kind = status_kind(status)
            if self.spec.key == "entrada":
                if selected != "Todos" and status != selected:
                    continue
            else:
                if selected == "Conciliados" and kind != "ok":
                    continue
                if selected == "Pendências" and kind == "ok":
                    continue
            if query and query not in searchable(record, self.spec.columns):
                continue
            records.append(record)
        return records

    def _show_result_details(self) -> None:
        result = self.result
        if self.spec.key == "folha":
            self.details.controls = [
                ft.Text(
                    f"{result.company}  •  Competência {result.period_end:%m/%Y}  •  "
                    f"Proventos {format_value(result.earnings)}  •  Descontos {format_value(result.deductions)}  •  "
                    f"Líquido a pagar {format_value(result.net_payable)}  •  "
                    f"Líquidos importados {format_value(result.liquid_total)} "
                    f"({result.liquid_status}; diferença {format_value(result.liquid_difference)})  •  "
                    f"Eventos sem parametrização: {len(result.unparameterized_events)}  •  "
                    f"Férias: {result.vacation_employees} funcionário(s), "
                    f"{result.vacation_entries} lançamento(s) individualizado(s)  •  "
                    f"Excluídos: {result.ignored_rows} totalizadores e "
                    f"{result.excluded_rows} eventos duplicados do resumo mensal",
                    color=MUTED,
                    size=12,
                ),
                *(
                    [
                        ft.Text(
                            "⚠ " + self._unparameterized_events_message(),
                            color=RED,
                            size=12,
                        )
                    ]
                    if result.unparameterized_events
                    else []
                ),
            ]
            return
        if self.spec.key == "entrada":
            not_posted = sum(row.entry_date is None for row in result.rows)
            self.details.controls = [
                ft.Text(
                    f"{not_posted} nota(s) ainda não lançada(s)  •  "
                    "CE: alerta de 6 a 10 dias e atraso a partir de 11 dias  •  "
                    "Demais estados: alerta de 20 a 30 dias e atraso acima de 30 dias",
                    color=MUTED,
                    size=12,
                )
            ]
            return
        if self.spec.key == "receber":
            client_difference = (
                result.client_accounting_total - result.client_financial_total
            )
            self.details.controls = [
                self._comparison_line(
                    "Clientes",
                    "Balancete",
                    result.client_accounting_total,
                    "Posição por cliente",
                    result.client_financial_total,
                    client_difference,
                    "Conciliado"
                    if abs(client_difference) <= Decimal("0.01")
                    else "Divergente",
                ),
                self._comparison_line(
                    "Notas a faturar",
                    "Borderô",
                    result.billing.source_value,
                    "Razão a faturar",
                    result.billing.accounting_value,
                    result.billing.difference,
                    result.billing.status,
                ),
                self._comparison_line(
                    "Comissões",
                    "Agregados lançados",
                    result.commissions.source_value,
                    "Razão",
                    result.commissions.accounting_value,
                    result.commissions.difference,
                    result.commissions.status,
                ),
            ]
            return
        if self.spec.key == "receita":
            difference = result.cmflex_total - result.opera_total
            self.details.controls = [
                self._comparison_line(
                    "Receita",
                    "Contabilidade",
                    result.cmflex_total,
                    "Opera",
                    result.opera_total,
                    difference,
                    self._difference_status(difference),
                )
            ]
            return
        if self.spec.key == "cupons_hospede":
            journal_total = sum(
                (row.journal_value or Decimal() for row in result.coupons), Decimal()
            )
            difference = result.total_pdv - journal_total
            self.details.controls = [
                self._comparison_line(
                    "Cupons cobrados",
                    "BI/PDV",
                    result.total_pdv,
                    "Conta do hóspede",
                    journal_total,
                    difference,
                    self._difference_status(difference),
                )
            ]
            return
        if self.spec.key == "rps":
            opera = sum(
                (row.opera_value or Decimal() for row in result.rows), Decimal()
            )
            fiscal = sum(
                (row.fiscal_value or Decimal() for row in result.rows), Decimal()
            )
            city = sum((row.city_value or Decimal() for row in result.rows), Decimal())
            opera_fiscal = opera - fiscal
            fiscal_city = fiscal - city
            self.details.controls = [
                self._comparison_line(
                    "Integração Fiscal",
                    "Opera",
                    opera,
                    "Fiscal",
                    fiscal,
                    opera_fiscal,
                    self._difference_status(opera_fiscal),
                ),
                self._comparison_line(
                    "Emissão de NFS-e",
                    "Fiscal",
                    fiscal,
                    "Prefeitura",
                    city,
                    fiscal_city,
                    self._difference_status(fiscal_city),
                ),
            ]
            return
        if self.spec.key == "cupons":
            simphony_fiscal = result.simphony_total - result.fiscal_total
            fiscal_sefaz = result.fiscal_total - result.sefaz_total
            self.details.controls = [
                ft.Text(
                    f"Hotel selecionado: {result.hotel}",
                    color=MUTED,
                    size=12,
                    weight=ft.FontWeight.BOLD,
                ),
                self._comparison_line(
                    "Integração Fiscal",
                    "Simphony",
                    result.simphony_total,
                    "Fiscal",
                    result.fiscal_total,
                    simphony_fiscal,
                    self._difference_status(simphony_fiscal),
                ),
                self._comparison_line(
                    "Integração SEFAZ",
                    "Fiscal",
                    result.fiscal_total,
                    "SEFAZ",
                    result.sefaz_total,
                    fiscal_sefaz,
                    self._difference_status(fiscal_sefaz),
                ),
            ]
            return
        if self.spec.key == "servicos":
            external_notes: dict[tuple[str, str], Decimal] = {}
            cap_notes: dict[tuple[str, str], Decimal] = {}
            city_taxes: dict[tuple[str, str], Decimal] = {}
            cap_taxes: dict[tuple[str, str], Decimal] = {}
            for row in result.rows:
                key = (row.cnpj or row.provider, row.number)
                if row.gross is not None:
                    external_notes.setdefault(key, row.gross)
                if row.cap_gross is not None:
                    cap_notes.setdefault(key, row.cap_gross)
                if row.iss is not None:
                    city_taxes.setdefault(key, row.iss)
                if row.cap_iss is not None:
                    cap_taxes.setdefault(key, row.cap_iss)
            external_gross = sum(external_notes.values(), Decimal())
            cap_gross = sum(cap_notes.values(), Decimal())
            city_iss = sum(city_taxes.values(), Decimal())
            cap_iss = sum(cap_taxes.values(), Decimal())
            gross_difference = external_gross - cap_gross
            iss_difference = city_iss - cap_iss
            self.details.controls = [
                self._comparison_line(
                    "Notas de serviço",
                    "Prefeitura/Portal",
                    external_gross,
                    "CAP",
                    cap_gross,
                    gross_difference,
                    self._difference_status(gross_difference),
                ),
                self._comparison_line(
                    "ISS retido",
                    "Prefeitura",
                    city_iss,
                    "CAP",
                    cap_iss,
                    iss_difference,
                    self._difference_status(iss_difference),
                ),
            ]
            return
        if self.spec.key == "pagar":
            checks = (result.suppliers, result.advances, *result.taxes)
            self.details.controls = [
                self._comparison_line(
                    check.name,
                    "Financeiro",
                    check.financial,
                    "Contabilidade",
                    check.accounting,
                    check.difference,
                    check.status,
                )
                for check in checks
            ]
            return
        if self.spec.key == "custos":
            lines = []
            for analysis, source_name in (
                ("Entradas", "CAP"),
                ("Saldo final", "Inventário"),
            ):
                rows = [row for row in result if row.analysis == analysis]
                source = sum((row.source for row in rows), Decimal())
                accounting = sum((row.accounting for row in rows), Decimal())
                difference = source - accounting
                lines.append(
                    self._comparison_line(
                        analysis,
                        source_name,
                        source,
                        "Contabilidade",
                        accounting,
                        difference,
                        self._difference_status(difference),
                    )
                )
            self.details.controls = lines
            return
        details = result_details(result)
        self.details.controls = (
            [
                ft.Text(
                    "  •  ".join(f"{key}: {value}" for key, value in details.items()),
                    color=MUTED,
                    size=12,
                    max_lines=2,
                    overflow=ft.TextOverflow.ELLIPSIS,
                )
            ]
            if details
            else []
        )

    @staticmethod
    def _difference_status(difference: Decimal) -> str:
        return "Conciliado" if abs(difference) <= Decimal("0.01") else "Divergente"

    @staticmethod
    def _comparison_line(
        title: str,
        first_label: str,
        first_value,
        second_label: str,
        second_value,
        difference,
        status: str,
    ) -> ft.Text:
        color = GREEN if status_kind(status) == "ok" else RED
        return ft.Text(
            spans=[
                ft.TextSpan(
                    f"{title}: ",
                    style=ft.TextStyle(weight=ft.FontWeight.BOLD, color=TEXT),
                ),
                ft.TextSpan(f"{first_label} {format_value(first_value)}  •  "),
                ft.TextSpan(f"{second_label} {format_value(second_value)}  •  "),
                ft.TextSpan(f"Diferença {format_value(difference)}  •  "),
                ft.TextSpan(
                    status, style=ft.TextStyle(weight=ft.FontWeight.BOLD, color=color)
                ),
            ],
            color=MUTED,
            size=12,
        )

    def _render_table(self) -> None:
        records = self._filtered()
        viewport_height = self.page.height or 900
        page_size = max(
            self.MIN_PAGE_SIZE,
            min(25, int((viewport_height - 300) // 38)),
        )
        pages = max(1, math.ceil(len(records) / page_size))
        self.current_page = min(self.current_page, pages - 1)
        start = self.current_page * page_size
        visible_records = records[start : start + page_size]

        header = ft.Row(
            [
                self._table_cell(column, column.label, TEXT, header=True)
                for column in self.spec.columns
            ],
            spacing=0,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        rows: list[ft.Control] = []
        for index, record in enumerate(visible_records):
            status = record_status(record)
            color = {"ok": GREEN, "info": YELLOW, "error": RED}[status_kind(status)]
            cells = [
                self._table_cell(
                    column,
                    format_value(
                        status
                        if column.key == "status"
                        else record_value(record, column.key)
                    ),
                    color if column.key in {"status", "difference"} else TEXT,
                )
                for column in self.spec.columns
            ]
            rows.append(
                ft.Container(
                    content=ft.Row(
                        cells,
                        spacing=0,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    height=38,
                    bgcolor=(
                        ft.Colors.SURFACE_CONTAINER_LOW
                        if index % 2 == 0
                        else PAGE_BACKGROUND
                    ),
                    border=ft.Border(bottom=ft.BorderSide(1, BORDER)),
                )
            )

        table = ft.Container(
            content=ft.Column(
                [
                    ft.Container(
                        header,
                        height=42,
                        bgcolor=CARD,
                        border=ft.Border(
                            bottom=ft.BorderSide(1, ft.Colors.OUTLINE)
                        ),
                    ),
                    *rows,
                ],
                spacing=0,
            ),
            border=ft.Border.all(1, BORDER),
            border_radius=10,
            clip_behavior=ft.ClipBehavior.HARD_EDGE,
            width=(
                None
                if len(self.spec.columns) <= 7
                else sum(
                    self._table_cell_width(column) for column in self.spec.columns
                )
            ),
            expand=len(self.spec.columns) <= 7,
        )
        if len(self.spec.columns) <= 7:
            self.table_host.content = ft.Column(
                [table],
                scroll=ft.ScrollMode.AUTO,
                expand=True,
                spacing=0,
                horizontal_alignment=ft.CrossAxisAlignment.STRETCH,
            )
        else:
            self.table_host.content = ft.Column(
                [
                    ft.Row(
                        [table],
                        scroll=ft.ScrollMode.AUTO,
                        vertical_alignment=ft.CrossAxisAlignment.START,
                    )
                ],
                scroll=ft.ScrollMode.AUTO,
                expand=True,
                spacing=0,
            )
        self.page_text.value = (
            f"Página {self.current_page + 1} de {pages} • {len(records)} registro(s)"
        )
        self.previous.disabled = self.current_page == 0
        self.next.disabled = self.current_page + 1 >= pages

    def _table_cell(
        self, column, value: str, color: str, *, header: bool = False
    ) -> ft.Container:
        alignment = (
            ft.Alignment.CENTER_RIGHT if column.numeric else ft.Alignment.CENTER_LEFT
        )
        return ft.Container(
            content=ft.Text(
                value,
                color=color,
                size=12 if len(self.spec.columns) <= 7 else 11,
                weight=ft.FontWeight.BOLD if header else ft.FontWeight.NORMAL,
                no_wrap=True,
                overflow=ft.TextOverflow.ELLIPSIS,
                tooltip=None if header else value,
                text_align=ft.TextAlign.RIGHT if column.numeric else ft.TextAlign.LEFT,
            ),
            padding=ft.Padding(left=14, top=0, right=14, bottom=0),
            alignment=alignment,
            width=(
                None
                if len(self.spec.columns) <= 7
                else self._table_cell_width(column)
            ),
            expand=(
                2
                if len(self.spec.columns) <= 7
                and column.key in {"identification", "detail"}
                else len(self.spec.columns) <= 7
            ),
        )

    @staticmethod
    def _table_cell_width(column) -> int:
        wide = {
            "description",
            "detail",
            "customer",
            "provider",
            "supplier",
            "organogram",
            "name",
            "guest",
        }
        medium = {
            "document",
            "key",
            "company",
            "source",
            "analysis",
            "status",
            "item",
            "comprador",
            "category",
        }
        if column.key in wide:
            return 300
        if column.key in medium:
            return 210
        return 150

    def _update_metrics(self) -> None:
        kinds = [status_kind(record_status(record)) for record in self.records]
        total, ok, info = len(kinds), kinds.count("ok"), kinds.count("info")
        error = total - ok - info
        labels = ("Registros", "Conciliados", "Pendências", "Informativos")
        values = (total, ok, error, info)
        if self.spec.key == "folha":
            labels = (
                "Lançamentos",
                "Prontos para importar",
                "De/para incompleto",
                "Diferença dos líquidos",
            )
            values = (
                total,
                self.result.ready,
                total - self.result.ready,
                format_value(self.result.liquid_difference),
            )
            self.card_values[3].color = (
                GREEN
                if self.result.liquid_status == "Conciliado"
                else RED
            )
            ok, error, info = self.result.ready, total - self.result.ready, 0
        elif self.spec.key == "entrada":
            labels = ("Notas", "Em dia", "Em atraso", "Em alerta")
            values = (total, ok, error, info)
        for title, value_control, label, amount in zip(
            self.card_titles, self.card_values, labels, values
        ):
            title.value = label
            value_control.value = str(amount)
        ratio = ok / total if total else 0
        self.quality_value.value = f"{ratio:.1%}"

    def _filter_changed(self, _event=None) -> None:
        self.current_page = 0
        self._render_table()
        self.page.update()

    def _previous(self, _event=None) -> None:
        if self.current_page:
            self.current_page -= 1
            self._render_table()
            self.page.update()

    def _next(self, _event=None) -> None:
        self.current_page += 1
        self._render_table()
        self.page.update()

    def _clear(self, _event=None) -> None:
        self.result = None
        self.records = []
        self.source_paths = ()
        self.source_payloads = ()
        self.current_page = 0
        self.search.value = ""
        self.status_filter.value = "Todos"
        self.export_button.disabled = True
        self.details_button.visible = False
        self.metrics.visible = False
        self.file_info.visible = True
        self.file_summary.value = "Arquivos necessários"
        self.file_hint.value = self._file_guidance()
        self.file_summary.tooltip = None
        self.details.controls = []
        for title, label in zip(
            self.card_titles, ("Registros", "Conciliados", "Pendências", "Informativos")
        ):
            title.value = label
        for value in self.card_values:
            value.value = "—"
        self.quality_value.value = "0%"
        self._render_table()
        self.set_status("Seleção limpa", 0)
        self.page.update()

    def _show_summary(self, _event=None) -> None:
        if self.result is None:
            return
        metrics = "  •  ".join(
            f"{title.value}: {value.value}"
            for title, value in zip(
                [*self.card_titles, self.quality_title],
                [*self.card_values, self.quality_value],
            )
        )
        content: list[ft.Control] = [
            ft.Text(self.file_summary.value, weight=ft.FontWeight.BOLD),
            ft.Text(self.file_summary.tooltip or "", color=MUTED, size=11),
            ft.Divider(color=BORDER),
            ft.Text(metrics, color=MUTED),
        ]
        if self.details.controls:
            content.extend([ft.Divider(color=BORDER), *self.details.controls])
        dialog = ft.AlertDialog(
            modal=True,
            title="Resumo da conferência",
            content=ft.Column(
                content, spacing=8, tight=True, scroll=ft.ScrollMode.AUTO
            ),
            actions=[ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog())],
        )
        self.page.show_dialog(dialog)

    def _show_payroll_event_settings(self, _event=None) -> None:
        try:
            codes = configured_exclusions()
        except (OSError, sqlite3.Error):
            LOGGER.exception("Falha ao carregar a lista de eventos da folha.")
            self._show_error(ValueError("Não foi possível carregar os eventos desconsiderados."))
            return

        field = ft.TextField(label="Código do evento", keyboard_type=ft.KeyboardType.NUMBER)
        saved = ft.Column(spacing=0, scroll=ft.ScrollMode.AUTO)
        saved_area = ft.Container(content=saved)
        feedback = ft.Text()

        def show_codes(current_codes: frozenset[str]) -> None:
            saved_area.height = min(len(current_codes) * 44, 176) if current_codes else 24
            saved.controls = [
                ft.Row(
                    [
                        ft.Text(code, expand=True),
                        ft.Button(
                            "Remover",
                            tooltip=f"Remover código {code}",
                            on_click=lambda _, selected_code=code: save(selected_code, False),
                        ),
                    ],
                    height=44,
                )
                for code in sorted(current_codes, key=int)
            ] or [ft.Text("Nenhum código adicionado pela tela.")]

        def save(code: str, excluded: bool) -> None:
            field.error_text = None
            feedback.value = ""
            try:
                changed = set_event_exclusion(code, excluded)
                show_codes(configured_exclusions())
            except ValueError as error:
                field.error_text = str(error)
            except (OSError, sqlite3.Error):
                LOGGER.exception("Falha ao atualizar a lista de eventos da folha.")
                feedback.value = "Não foi possível atualizar a lista. Tente novamente."
            else:
                if changed:
                    if excluded:
                        field.value = ""
                    if not excluded and code in NON_ACCOUNTING_EVENTS:
                        feedback.value = f"{code} removido da lista. O código continua na regra padrão."
                    else:
                        feedback.value = "Lista atualizada. A alteração vale no próximo processamento."
                else:
                    feedback.value = (
                        "Código já adicionado pela tela."
                        if excluded else "Código não consta na lista adicionada pela tela."
                    )
            self.page.update()

        show_codes(codes)
        field.on_submit = lambda _: save(field.value or "", True)

        def open_mappings(_event) -> None:
            self.page.pop_dialog()
            self._show_payroll_event_mappings()

        self.page.show_dialog(
            ft.AlertDialog(
                modal=True,
                title="Eventos desconsiderados",
                content=ft.Container(
                    width=400,
                    content=ft.Column(
                        [
                            ft.Text(
                                "A lista vale para todas as folhas processadas no HERMES. "
                                "Adicione somente códigos que não devem gerar lançamentos."
                            ),
                            ft.Button("Parametrizar eventos", on_click=open_mappings),
                            field,
                            ft.Text("Códigos adicionados pela tela", weight=ft.FontWeight.BOLD),
                            saved_area,
                            feedback,
                        ],
                        tight=True,
                    ),
                ),
                actions=[
                    ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog()),
                    ft.FilledButton("Adicionar", on_click=lambda _: save(field.value or "", True)),
                ],
            )
        )

    def _show_payroll_event_mappings(self) -> None:
        field = ft.TextField(label="Cole a parametrização", multiline=True, min_lines=2, max_lines=3)
        saved = ft.Column(spacing=0, scroll=ft.ScrollMode.AUTO)
        saved_area = ft.Container(content=saved)
        feedback = ft.Text()

        def refresh() -> None:
            _, mappings = configured_event_settings()
            saved_area.height = min(len(mappings) * 52, 156) if mappings else 24
            saved.controls = [
                ft.Row(
                    [
                        ft.Text(f"{code} · D {debit} · C {credit}", expand=True),
                        ft.Button(
                            "Remover",
                            tooltip=f"Remover parametrização do evento {code}",
                            on_click=lambda _, selected_code=code: save(selected_code),
                        ),
                    ],
                    height=52,
                )
                for code, (debit, credit) in sorted(mappings.items(), key=lambda item: int(item[0]))
            ] or [ft.Text("Nenhuma parametrização adicionada pela tela.")]

        def save(remove_code: str | None = None) -> None:
            field.error_text = None
            feedback.value = ""
            try:
                if remove_code is None:
                    code = save_event_mapping(field.value or "")
                    message = f"Evento {code} salvo. Reprocesse a folha para aplicar."
                else:
                    remove_event_mapping(remove_code)
                    message = f"Parametrização do evento {remove_code} removida da lista."
                refresh()
            except ValueError as error:
                field.error_text = str(error)
            except (OSError, sqlite3.Error):
                LOGGER.exception("Falha ao gravar a parametrização da folha.")
                feedback.value = "Não foi possível atualizar a parametrização."
            else:
                if remove_code is None:
                    field.value = ""
                feedback.value = message
            self.page.update()

        try:
            refresh()
        except (OSError, sqlite3.Error):
            LOGGER.exception("Falha ao carregar a parametrização da folha.")
            self._show_error(ValueError("Não foi possível carregar a parametrização dos eventos."))
            return

        self.page.show_dialog(
            ft.AlertDialog(
                modal=True,
                title="Parametrizar eventos",
                content=ft.Container(
                    width=440,
                    content=ft.Column(
                        [
                            ft.Text("Cole um evento por vez. Exemplo: 4009 - D 201010101 / C 201010602"),
                            field,
                            ft.Text(
                                "Salvar atualiza as contas do evento para todas as folhas. "
                                "O cadastro remove a exclusão feita pela tela. "
                                "As exclusões do modelo da folha continuam valendo."
                            ),
                            ft.Text("Parametrizações adicionadas pela tela", weight=ft.FontWeight.BOLD),
                            saved_area,
                            feedback,
                        ],
                        tight=True,
                    ),
                ),
                actions=[
                    ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog()),
                    ft.FilledButton("Salvar", on_click=lambda _: save()),
                ],
            )
        )

    def _show_payroll_warnings(self) -> None:
        events = self.result.unparameterized_events
        liquid_ok = self.result.liquid_status == "Conciliado"
        liquid_color = GREEN if liquid_ok else RED
        dialog_width = min(max((self.page.width or 720) - 96, 320), 640)
        event_badges = ft.Row(
            controls=[
                ft.Container(
                    content=ft.Text(
                        event.event,
                        color=RED,
                        size=13,
                        weight=ft.FontWeight.BOLD,
                    ),
                    padding=ft.Padding(left=10, top=6, right=10, bottom=6),
                    border=ft.Border.all(1, RED),
                    border_radius=8,
                )
                for event in events
            ],
            spacing=8,
            wrap=True,
            run_spacing=8,
        )
        validation_sections: list[ft.Control] = [
            ft.Container(
                content=ft.Column(
                    [
                        ft.Row(
                            [
                                ft.Icon(
                                    (
                                        ft.Icons.CHECK_CIRCLE_OUTLINE_ROUNDED
                                        if liquid_ok
                                        else ft.Icons.ERROR_OUTLINE_ROUNDED
                                    ),
                                    color=liquid_color,
                                    size=20,
                                ),
                                ft.Text(
                                    "Conferência dos líquidos",
                                    weight=ft.FontWeight.BOLD,
                                    expand=True,
                                ),
                                ft.Text(
                                    self.result.liquid_status,
                                    color=liquid_color,
                                    weight=ft.FontWeight.BOLD,
                                ),
                            ],
                            spacing=10,
                        ),
                        ft.Text(
                            f"Líquido mensal: {format_value(self.result.monthly_liquid)}",
                            size=13,
                        ),
                        *(
                            [
                                ft.Text(
                                    "Líquido intermitente: "
                                    f"{format_value(self.result.intermittent_liquid)}",
                                    size=13,
                                )
                            ]
                            if self.result.intermittent_liquid
                            else []
                        ),
                        *(
                            [
                                ft.Text(
                                    "Líquido do contracheque: "
                                    f"{format_value(self.result.payslip_liquid)}",
                                    size=13,
                                )
                            ]
                            if self.result.payslip_liquid
                            else []
                        ),
                        ft.Text(
                            "Total conferido: "
                            f"{format_value(self.result.liquid_total)}",
                            size=13,
                            weight=ft.FontWeight.BOLD,
                        ),
                        ft.Text(
                            "Líquido a pagar da folha: "
                            f"{format_value(self.result.net_payable)}",
                            size=13,
                        ),
                        ft.Text(
                            f"Diferença: {format_value(self.result.liquid_difference)}",
                            color=liquid_color,
                            size=13,
                            weight=ft.FontWeight.BOLD,
                        ),
                    ],
                    spacing=6,
                    tight=True,
                ),
                padding=14,
                border=ft.Border.all(1, liquid_color),
                border_radius=10,
            )
        ]
        if events:
            validation_sections.append(
                ft.Container(
                    content=ft.Column(
                        [
                            ft.Text(
                                f"Foram encontrados {len(events)} evento(s) sem "
                                "contas contábeis configuradas:",
                                color=MUTED,
                                size=13,
                            ),
                            event_badges,
                        ],
                        spacing=10,
                        tight=True,
                    ),
                    padding=14,
                    border=ft.Border.all(1, RED),
                    border_radius=10,
                )
            )
        self.page.show_dialog(
            ft.AlertDialog(
                modal=True,
                content=ft.Container(
                    width=dialog_width,
                    content=ft.Column(
                        [
                            ft.Row(
                                [
                                    ft.Icon(
                                        ft.Icons.WARNING_AMBER_ROUNDED,
                                        color=RED,
                                        size=24,
                                    ),
                                    ft.Text(
                                        "Validações da folha de pagamento",
                                        size=22,
                                        weight=ft.FontWeight.BOLD,
                                        expand=True,
                                    ),
                                ],
                                spacing=12,
                                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            ),
                            ft.Divider(color=BORDER, height=20),
                            *validation_sections,
                        ],
                        spacing=14,
                        tight=True,
                        scroll=ft.ScrollMode.AUTO,
                    ),
                ),
                actions=[
                    ft.Button(
                        "Entendi",
                        icon=ft.Icons.CHECK_ROUNDED,
                        on_click=lambda _: self.page.pop_dialog(),
                    )
                ],
                actions_alignment=ft.MainAxisAlignment.END,
            )
        )

    def _unparameterized_events_message(self) -> str:
        events = self.result.unparameterized_events
        codes = ", ".join(event.event for event in events)
        return (
            f"Há {len(events)} evento(s) sem parametrização contábil neste mês: "
            f"{codes}."
        )

    def _show_error(self, error: Exception) -> None:
        dialog = ft.AlertDialog(
            modal=True,
            title="Não foi possível concluir",
            content=ft.Text(str(error)),
            actions=[ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog())],
        )
        self.page.show_dialog(dialog)


class DanfeView:
    """Tela especializada para download individual ou em lote de DANFEs."""

    MAX_VISIBLE_ROWS = 100

    def __init__(self, page: ft.Page, spec: AutomationSpec, set_status):
        self.page = page
        self.spec = spec
        self.set_status = set_status
        self.result: DanfeResult | None = None
        self._download_content: bytes | None = None
        self._download_file_name = ""
        self._download_extension = ""
        self.mode = ft.Dropdown(
            value="Individual",
            label="Modo",
            width=150,
            dense=True,
            options=[
                ft.DropdownOption(key="Individual", text="Individual"),
                ft.DropdownOption(key="Lote", text="Em lote"),
            ],
            on_select=self._mode_changed,
        )
        self.key = ft.TextField(
            label="Chave de acesso da NF-e",
            hint_text="Digite os 44 dígitos",
            prefix_icon=ft.Icons.KEY,
            max_length=54,
            expand=True,
            on_submit=self._download_individual,
        )
        self.individual_button = ft.FilledButton(
            "Consultar DANFE",
            icon=ft.Icons.PICTURE_AS_PDF,
            bgcolor=BLUE,
            color=ft.Colors.ON_PRIMARY,
            on_click=self._download_individual,
        )
        self.batch_button = ft.FilledButton(
            "Selecionar planilha e processar",
            icon=ft.Icons.FOLDER_ZIP,
            bgcolor=BLUE,
            color=ft.Colors.ON_PRIMARY,
            visible=False,
            on_click=self._download_batch,
        )
        self.result_download_button = ft.FilledButton(
            "Baixar resultado",
            icon=ft.Icons.DOWNLOAD,
            bgcolor=BLUE,
            color=ft.Colors.ON_PRIMARY,
            visible=False,
            on_click=self._download_result,
        )
        self.mode_hint = ft.Text(
            "Digite uma chave válida de 44 dígitos para baixar um único PDF.",
            color=MUTED,
            size=11,
        )
        self.metrics = ft.Text("Nenhuma consulta executada.", color=MUTED, size=12)
        self.table_host = ft.Container(expand=True)
        self.control = self._build()
        self._render_result()

    def _build(self) -> ft.Control:
        header = ft.Row(
            [
                ft.Column(
                    [
                        ft.Text(
                            "CARMEL HOTÉIS  •  HERMES",
                            size=10,
                            color=BLUE,
                            weight=ft.FontWeight.W_600,
                            style=ft.TextStyle(letter_spacing=1.6),
                        ),
                        ft.Text(self.spec.name, size=26, weight=ft.FontWeight.W_600),
                        ft.Text(self.spec.description, color=MUTED, size=12),
                    ],
                    spacing=2,
                    expand=True,
                ),
                self.mode,
                ft.Button(
                    "Limpar", icon=ft.Icons.DELETE_OUTLINE, on_click=self._clear
                ),
            ],
            spacing=12,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        self.input_row = ft.Row(
            [
                self.key,
                self.individual_button,
                self.batch_button,
                self.result_download_button,
            ],
            spacing=8,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )
        guidance = ft.Container(
            content=ft.Row(
                [
                    ft.Container(
                        ft.Icon(ft.Icons.PICTURE_AS_PDF, color=BLUE, size=18),
                        bgcolor=SELECTED_BACKGROUND,
                        border_radius=8,
                        padding=6,
                    ),
                    ft.Column(
                        [
                            ft.Text(
                                "Consulta e download de DANFE",
                                weight=ft.FontWeight.W_600,
                            ),
                            self.mode_hint,
                        ],
                        spacing=2,
                    ),
                ],
                spacing=10,
            ),
            bgcolor=SURFACE,
            border=ft.Border.all(1, BORDER),
            border_radius=10,
            padding=6,
        )
        return ft.Container(
            bgcolor=SURFACE,
            border=ft.Border.all(1, BORDER),
            border_radius=22,
            padding=18,
            expand=True,
            content=ft.Column(
                [
                    header,
                    guidance,
                    self.input_row,
                    ft.Container(
                        self.metrics,
                        bgcolor=CARD,
                        border=ft.Border.all(1, BORDER),
                        border_radius=10,
                        padding=10,
                    ),
                    self.table_host,
                ],
                spacing=10,
                expand=True,
            ),
        )

    def _mode_changed(self, event) -> None:
        batch = str(event.control.value) == "Lote"
        self.key.visible = not batch
        self.individual_button.visible = not batch
        self.batch_button.visible = batch
        self.mode_hint.value = (
            "Selecione uma planilha Excel. As chaves válidas serão localizadas "
            "em qualquer coluna ou aba; os demais conteúdos serão ignorados. "
            "O resultado será um ZIP com os PDFs e o arquivo resultados.csv."
            if batch
            else "Digite uma chave válida de 44 dígitos para baixar um único PDF."
        )
        self.page.update()

    def _set_busy(self, busy: bool) -> None:
        self.mode.disabled = busy
        self.key.disabled = busy
        self.individual_button.disabled = busy
        self.batch_button.disabled = busy
        self.result_download_button.disabled = busy

    def _set_download(
        self, content: bytes | None, file_name: str = "", extension: str = ""
    ) -> None:
        """Mantém o resultado apenas na memória da sessão até o usuário baixar."""
        self._download_content = content
        self._download_file_name = file_name
        self._download_extension = extension
        self.result_download_button.visible = content is not None
        if content is not None:
            self.result_download_button.text = f"Baixar {file_name}"

    async def _download_result(self, _event=None) -> None:
        if self._download_content is None:
            self._show_error(ValueError("Não existe resultado disponível para baixar."))
            return
        self.result_download_button.disabled = True
        self.set_status("Preparando o download...", None)
        self.page.update()
        try:
            await self._save_bytes(
                self._download_content,
                self._download_file_name,
                self._download_extension,
            )
        except TimeoutError:
            LOGGER.warning("O navegador não respondeu ao pedido de download")
            self.set_status(
                "O navegador não iniciou o download. O resultado continua disponível.",
                1,
            )
            self._show_error(
                TimeoutError(
                    "O navegador não respondeu ao pedido de download. "
                    "Feche esta mensagem e clique novamente em Baixar resultado."
                )
            )
        except Exception as error:
            LOGGER.exception("Falha ao entregar o resultado de DANFE ao navegador")
            self.set_status(
                "Não foi possível iniciar o download. O resultado continua disponível.",
                1,
            )
            self._show_error(error)
        else:
            self.set_status("Download enviado ao navegador", 1)
        finally:
            self.result_download_button.disabled = False
            self.page.update()

    def _render_progress(self, progress: DanfeProgress) -> None:
        ratio = progress.processed / progress.total if progress.total else 0
        last = ""
        if progress.last_record and progress.last_record.key:
            last = (
                f"  •  Última chave: ***{progress.last_record.key[-6:]} "
                f"({progress.last_record.status})"
            )
        self.metrics.value = (
            f"Andamento: {progress.processed} de {progress.total}  •  "
            f"Baixadas: {progress.downloaded}  •  Falhas: {progress.failed}  •  "
            f"Inválidas: {progress.invalid}  •  "
            f"Duplicadas ignoradas: {progress.duplicates}{last}"
        )
        self.set_status(
            f"Processando DANFEs: {progress.processed} de {progress.total}", ratio
        )

    async def _save_bytes(
        self, content: bytes, file_name: str, extension: str
    ) -> None:
        picker = ft.FilePicker()
        if self.page.web:
            await picker.save_file(
                dialog_title="Baixar resultado",
                file_name=file_name,
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=[extension],
                src_bytes=content,
            )
            return
        output = await picker.save_file(
            dialog_title="Salvar resultado",
            file_name=file_name,
            file_type=ft.FilePickerFileType.CUSTOM,
            allowed_extensions=[extension],
        )
        if not output:
            return
        path = Path(output)
        if path.suffix.casefold() != f".{extension}":
            path = path.with_suffix(f".{extension}")
        await asyncio.to_thread(path.write_bytes, content)

    async def _download_individual(self, _event=None) -> None:
        try:
            key = normalize_access_key(self.key.value or "")
        except ValueError as error:
            self._show_error(error)
            return
        started_at = time.monotonic()
        self._set_download(None)
        self._set_busy(True)
        self.set_status("Consultando DANFE...", None)
        self.page.update()
        try:
            async with DANFE_JOB_LIMITER:
                with tempfile.TemporaryDirectory(
                    prefix="hermes_danfe_individual_"
                ) as directory:
                    output = Path(directory) / f"{key}.pdf"
                    self.result = await asyncio.to_thread(
                        download_individual, key, output
                    )
                    content = await asyncio.to_thread(output.read_bytes)
            self._render_result()
            self._set_download(content, f"{key}.pdf", "pdf")
        except Exception as error:
            LOGGER.exception("Falha no download individual de DANFE")
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel="Não se aplica",
                success=False,
                file_count=0,
                duration_seconds=time.monotonic() - started_at,
                execution_mode="web" if self.page.web else "desktop",
                error_type=type(error).__name__,
                error=error,
            )
            self._show_error(error)
            self.set_status("Falha no download do DANFE", 0)
        else:
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel="Não se aplica",
                success=True,
                file_count=0,
                record_count=1,
                reconciled_count=1,
                pending_count=0,
                informational_count=0,
                duration_seconds=time.monotonic() - started_at,
                execution_mode="web" if self.page.web else "desktop",
            )
            self.set_status(
                "DANFE localizado. Clique em Baixar resultado para salvar o PDF.", 1
            )
        finally:
            self._set_busy(False)
            self.page.update()

    async def _download_batch(self, _event=None) -> None:
        picker = ft.FilePicker()
        files = await picker.pick_files(
            dialog_title="Planilha com as chaves das NF-e",
            allow_multiple=False,
            file_type=ft.FilePickerFileType.CUSTOM,
            allowed_extensions=list(self.spec.extensions),
            with_data=self.page.web,
            cancel_upload_on_window_blur=False,
        )
        if not files:
            return
        started_at = time.monotonic()
        self._set_download(None)
        self._set_busy(True)
        self.metrics.value = "Lendo e validando a planilha..."
        self.set_status("Consultando DANFEs do lote...", None)
        self.page.update()
        try:
            total_size = validate_upload(files, self.page.web)
            async with DANFE_JOB_LIMITER:
                with tempfile.TemporaryDirectory(
                    prefix="hermes_danfe_lote_"
                ) as directory:
                    temp = Path(directory)
                    selected = files[0]
                    if self.page.web:
                        if selected.bytes is None:
                            raise ValueError(
                                "O navegador não enviou o conteúdo da planilha."
                            )
                        spreadsheet = temp / (Path(selected.name).name or "lote.xlsx")
                        spreadsheet.write_bytes(selected.bytes)
                    else:
                        if not selected.path:
                            raise ValueError("Não foi possível acessar a planilha.")
                        spreadsheet = Path(selected.path)
                    output = temp / "danfes_resultado.zip"
                    progress_queue: asyncio.Queue[DanfeProgress] = asyncio.Queue()
                    event_loop = asyncio.get_running_loop()

                    def report_progress(progress: DanfeProgress) -> None:
                        event_loop.call_soon_threadsafe(
                            progress_queue.put_nowait, progress
                        )

                    worker = asyncio.create_task(
                        asyncio.to_thread(
                            download_batch,
                            spreadsheet,
                            output,
                            progress_callback=report_progress,
                        )
                    )
                    while not worker.done():
                        try:
                            progress = await asyncio.wait_for(
                                progress_queue.get(), timeout=0.25
                            )
                        except TimeoutError:
                            continue
                        self._render_progress(progress)
                        self.page.update()
                    self.result = await worker
                    await asyncio.sleep(0)
                    while not progress_queue.empty():
                        self._render_progress(progress_queue.get_nowait())
                        self.page.update()
                    content = await asyncio.to_thread(output.read_bytes)
            self._render_result()
            self._set_download(content, "danfes_resultado.zip", "zip")
        except Exception as error:
            LOGGER.exception("Falha no download de DANFEs em lote")
            self.metrics.value = f"Processamento interrompido: {error}"
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel="Não se aplica",
                success=False,
                file_count=1,
                total_bytes=total_size if "total_size" in locals() else 0,
                duration_seconds=time.monotonic() - started_at,
                execution_mode="web" if self.page.web else "desktop",
                error_type=type(error).__name__,
                error=error,
            )
            self._show_error(error)
            self.set_status("Falha no lote de DANFEs", 0)
        else:
            assert self.result is not None
            automation_event(
                automation=self.spec.key,
                automation_name=self.spec.name,
                hotel="Não se aplica",
                success=self.result.failed == 0 and self.result.invalid == 0,
                file_count=1,
                total_bytes=total_size,
                record_count=self.result.requested + self.result.invalid,
                reconciled_count=self.result.downloaded,
                pending_count=self.result.failed + self.result.invalid,
                informational_count=self.result.duplicates,
                duration_seconds=time.monotonic() - started_at,
                execution_mode="web" if self.page.web else "desktop",
            )
            self.set_status(
                f"Lote concluído: {self.result.downloaded} DANFE(s). "
                "Clique em Baixar resultado para salvar o ZIP.",
                1,
            )
        finally:
            self._set_busy(False)
            self.page.update()

    def _render_result(self) -> None:
        if self.result is None:
            self.table_host.content = ft.Container(
                ft.Text("O resultado da consulta será exibido aqui.", color=MUTED),
                alignment=ft.Alignment.CENTER,
                expand=True,
            )
            return
        result = self.result
        self.metrics.value = (
            f"Solicitadas: {result.requested}  •  Baixadas: {result.downloaded}  •  "
            f"Falhas: {result.failed}  •  Inválidas: {result.invalid}  •  "
            f"Duplicadas ignoradas: {result.duplicates}"
        )
        ordered = sorted(result.rows, key=lambda row: row.status == "Baixado")
        visible = ordered[: self.MAX_VISIBLE_ROWS]
        header = ft.Container(
            ft.Row(
                [
                    ft.Text("Linha", width=70, weight=ft.FontWeight.BOLD),
                    ft.Text("Chave", width=360, weight=ft.FontWeight.BOLD),
                    ft.Text("Resultado", width=120, weight=ft.FontWeight.BOLD),
                    ft.Text("Detalhe", expand=True, weight=ft.FontWeight.BOLD),
                ],
                spacing=8,
            ),
            bgcolor=CARD,
            padding=10,
        )
        rows = []
        for index, record in enumerate(visible):
            color = GREEN if record.status == "Baixado" else RED
            rows.append(
                ft.Container(
                    ft.Row(
                        [
                            ft.Text(str(record.source_row or "—"), width=70),
                            ft.Text(record.key or "—", width=360),
                            ft.Text(record.status, width=120, color=color),
                            ft.Text(record.detail, expand=True),
                        ],
                        spacing=8,
                    ),
                    bgcolor=(
                        ft.Colors.SURFACE_CONTAINER_LOW
                        if index % 2 == 0
                        else PAGE_BACKGROUND
                    ),
                    border=ft.Border(bottom=ft.BorderSide(1, BORDER)),
                    padding=8,
                )
            )
        note = (
            ft.Text(
                f"Exibindo {len(visible)} de {len(result.rows)} registros. "
                "O lote completo consta em resultados.csv.",
                color=MUTED,
                size=11,
            )
            if len(result.rows) > len(visible)
            else ft.Container()
        )
        self.table_host.content = ft.Column(
            [header, *rows, note], spacing=0, scroll=ft.ScrollMode.AUTO, expand=True
        )

    def _clear(self, _event=None) -> None:
        self.result = None
        self._set_download(None)
        self.key.value = ""
        self.metrics.value = "Nenhuma consulta executada."
        self._render_result()
        self.set_status("Seleção limpa", 0)
        self.page.update()

    def _show_error(self, error: Exception) -> None:
        self.page.show_dialog(
            ft.AlertDialog(
                modal=True,
                title="Não foi possível concluir",
                content=ft.Text(str(error)),
                actions=[
                    ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog())
                ],
            )
        )


class HermesApp:
    def __init__(self, page: ft.Page):
        self.page = page
        self.current: AutomationView | DanfeView | None = None
        self.selected_index = 0
        self.sidebar_expanded = False
        self.sidebar_animating = False
        self.content = ft.Container(expand=True)
        self.status_text = ft.Text("Pronto", color=MUTED, size=12)
        self.progress = ft.ProgressBar(
            value=0, color=BLUE, bgcolor=PROGRESS_BACKGROUND, bar_height=4
        )
        self.navigation_icons = (
            ft.Icons.COMPARE_ARROWS,
            ft.Icons.HOTEL,
            ft.Icons.PAYMENTS,
            ft.Icons.RECEIPT_LONG,
            ft.Icons.CLOUD_SYNC,
            ft.Icons.DESCRIPTION,
            ft.Icons.SCHEDULE,
            ft.Icons.POINT_OF_SALE,
            ft.Icons.REQUEST_QUOTE,
            ft.Icons.ACCOUNT_BALANCE_WALLET,
            ft.Icons.ACCOUNT_BALANCE,
            ft.Icons.INVENTORY_2,
            ft.Icons.PICTURE_AS_PDF,
        )
        self.sidebar_body = ft.Container(
            expand=True,
            opacity=1,
            animate_opacity=ft.Animation(
                140, ft.AnimationCurve.EASE_IN_OUT_CUBIC
            ),
        )
        self.sidebar = ft.Container(
            content=self.sidebar_body,
            width=96,
            bgcolor=SIDEBAR_BACKGROUND,
            border=ft.Border(right=ft.BorderSide(1, BORDER)),
            animate_size=ft.Animation(300, ft.AnimationCurve.EASE_IN_OUT_CUBIC),
            clip_behavior=ft.ClipBehavior.HARD_EDGE,
        )
        self._render_sidebar()

    def build(self) -> None:
        self.page.title = "HERMES | Carmel Hotéis"
        self.page.window.icon = str(WINDOW_ICON_PATH)
        configure_page_appearance(self.page)
        self.page.window.width = 1500
        self.page.window.height = 900
        self.page.window.min_width = 1000
        self.page.window.min_height = 680
        footer = ft.Container(
            content=ft.Column([self.status_text, self.progress], spacing=6),
            bgcolor=FOOTER_BACKGROUND,
            border=ft.Border(top=ft.BorderSide(1, BORDER)),
            padding=ft.Padding(left=18, top=9, right=18, bottom=11),
        )
        body = ft.Row(
            [
                self.sidebar,
                ft.Container(
                    self.content,
                    padding=ft.Padding(left=20, top=18, right=20, bottom=14),
                    expand=True,
                ),
            ],
            spacing=0,
            expand=True,
        )
        self.page.add(ft.Column([body, footer], spacing=0, expand=True))
        self._show(0)

    def _show(self, index: int) -> None:
        self.selected_index = index
        view = DanfeView if SPECS[index].key == "danfe" else AutomationView
        self.current = view(self.page, SPECS[index], self.set_status)
        self.content.content = self.current.control
        self._render_sidebar()
        self.set_status(f"{SPECS[index].name} carregada", 0)
        self.page.update()

    async def _toggle_rail(self, _event=None) -> None:
        if self.sidebar_animating:
            return

        self.sidebar_animating = True
        self.sidebar_body.opacity = 0
        self.page.update()
        await asyncio.sleep(0.09)

        self.sidebar_expanded = not self.sidebar_expanded
        self.sidebar.width = 292 if self.sidebar_expanded else 96
        self._render_sidebar()
        self.page.update()
        await asyncio.sleep(0.08)

        self.sidebar_body.opacity = 1
        self.page.update()
        await asyncio.sleep(0.14)
        self.sidebar_animating = False

    def _toggle_theme(self, _event=None) -> None:
        self.page.theme_mode = next_theme_mode(self.page.theme_mode)
        self._render_sidebar()
        self.page.update()

    def _show_about(self, _event=None) -> None:
        logo_source = (
            CARMEL_ICON_WHITE_SOURCE
            if self.page.theme_mode == ft.ThemeMode.DARK
            else LOGO_SOURCE
        )
        dialog = ft.AlertDialog(
            modal=True,
            title=ft.Row(
                [
                    ft.Image(
                        src=logo_source,
                        width=34,
                        height=34,
                        fit=ft.BoxFit.CONTAIN,
                    ),
                    ft.Text("HERMES | Carmel Hotéis", weight=ft.FontWeight.W_600),
                ],
                spacing=10,
                tight=True,
            ),
            content=ft.Column(
                [
                    ft.Text("Central de automações contábeis", color=MUTED),
                    ft.Text("Versão 1.0.0", size=12, color=MUTED),
                    ft.Divider(color=BORDER),
                    ft.Text("Desenvolvido por Magno Alves", weight=ft.FontWeight.W_600),
                ],
                spacing=8,
                tight=True,
                width=330,
            ),
            actions=[ft.Button("Fechar", on_click=lambda _: self.page.pop_dialog())],
        )
        self.page.show_dialog(dialog)

    def _render_sidebar(self) -> None:
        logo_size = 42 if self.sidebar_expanded else 34
        logo_source = (
            CARMEL_ICON_WHITE_SOURCE
            if self.page.theme_mode == ft.ThemeMode.DARK
            else LOGO_SOURCE
        )
        logo = ft.Image(
            src=logo_source,
            width=logo_size,
            height=logo_size,
            fit=ft.BoxFit.CONTAIN,
            tooltip="HERMES | Carmel Hotéis",
        )
        brand = (
            ft.Row(
                [
                    logo,
                    ft.Column(
                        [
                            ft.Text(
                                "HERMES",
                                size=17,
                                weight=ft.FontWeight.W_600,
                                color=TEXT,
                            ),
                            ft.Text(
                                "CARMEL HOTÉIS",
                                size=9,
                                color=MUTED,
                                weight=ft.FontWeight.W_600,
                                style=ft.TextStyle(letter_spacing=1.4),
                            ),
                        ],
                        spacing=0,
                        tight=True,
                    ),
                ],
                spacing=10,
                tight=True,
            )
            if self.sidebar_expanded
            else logo
        )
        toggle = ft.IconButton(
            ft.Icons.CHEVRON_LEFT if self.sidebar_expanded else ft.Icons.MENU,
            tooltip="Recolher menu" if self.sidebar_expanded else "Abrir menu",
            on_click=self._toggle_rail,
        )
        header = (
            ft.Row([brand, toggle], alignment=ft.MainAxisAlignment.SPACE_BETWEEN)
            if self.sidebar_expanded
            else ft.Column(
                [brand, toggle],
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                spacing=4,
            )
        )
        buttons = []
        for index, (spec, icon) in enumerate(zip(SPECS, self.navigation_icons)):
            selected = index == self.selected_index
            icon_control = ft.Icon(
                icon, size=20, color=SELECTED_FOREGROUND if selected else MUTED
            )
            content = (
                ft.Row(
                    [
                        icon_control,
                        ft.Text(
                            spec.name, size=12, weight=ft.FontWeight.W_600, color=TEXT
                        ),
                    ],
                    spacing=12,
                    alignment=ft.MainAxisAlignment.START,
                )
                if self.sidebar_expanded
                else icon_control
            )
            buttons.append(
                ft.Container(
                    content=content,
                    height=46,
                    padding=ft.Padding(
                        left=16 if self.sidebar_expanded else 0,
                        top=0,
                        right=12 if self.sidebar_expanded else 0,
                        bottom=0,
                    ),
                    margin=ft.Margin(left=8, top=0, right=8, bottom=0),
                    alignment=ft.Alignment.CENTER_LEFT
                    if self.sidebar_expanded
                    else ft.Alignment.CENTER,
                    bgcolor=(
                        SELECTED_BACKGROUND if selected else ft.Colors.TRANSPARENT
                    ),
                    border_radius=12,
                    tooltip=None if self.sidebar_expanded else spec.name,
                    on_click=lambda _event, current=index: self._show(current),
                )
            )
        about_icon = ft.Icon(ft.Icons.INFO_OUTLINE, size=19, color=MUTED)
        about_content = (
            ft.Row(
                [
                    about_icon,
                    ft.Text("Sobre", size=12, color=MUTED),
                ],
                spacing=12,
                tight=True,
            )
            if self.sidebar_expanded
            else about_icon
        )
        about = ft.Container(
            content=about_content,
            height=38,
            padding=ft.Padding(
                left=18 if self.sidebar_expanded else 0,
                top=0,
                right=12 if self.sidebar_expanded else 0,
                bottom=0,
            ),
            alignment=ft.Alignment.CENTER_LEFT
            if self.sidebar_expanded
            else ft.Alignment.CENTER,
            border_radius=9,
            tooltip=None if self.sidebar_expanded else "Sobre o HERMES",
            on_click=self._show_about,
        )
        dark_mode = self.page.theme_mode == ft.ThemeMode.DARK
        theme_label = "Modo claro" if dark_mode else "Modo escuro"
        theme_icon = ft.Icon(
            ft.Icons.LIGHT_MODE if dark_mode else ft.Icons.DARK_MODE,
            size=19,
            color=MUTED,
        )
        theme_content = (
            ft.Row(
                [theme_icon, ft.Text(theme_label, size=12, color=MUTED)],
                spacing=12,
                tight=True,
            )
            if self.sidebar_expanded
            else theme_icon
        )
        theme_toggle = ft.Container(
            content=theme_content,
            height=38,
            padding=ft.Padding(
                left=18 if self.sidebar_expanded else 0,
                top=0,
                right=12 if self.sidebar_expanded else 0,
                bottom=0,
            ),
            alignment=(
                ft.Alignment.CENTER_LEFT
                if self.sidebar_expanded
                else ft.Alignment.CENTER
            ),
            border_radius=9,
            tooltip=None if self.sidebar_expanded else theme_label,
            on_click=self._toggle_theme,
        )
        self.sidebar_body.content = ft.Column(
            [
                ft.Container(
                    header, padding=ft.Padding(left=14, top=16, right=10, bottom=12)
                ),
                ft.Divider(height=1, color=BORDER),
                ft.Column(buttons, spacing=4, scroll=ft.ScrollMode.AUTO, expand=True),
                ft.Divider(height=1, color=BORDER),
                ft.Container(
                    ft.Column([theme_toggle, about], spacing=2),
                    padding=ft.Padding(left=8, top=0, right=8, bottom=10),
                ),
            ],
            spacing=10,
            expand=True,
        )

    def set_status(self, message: str, progress: float | None) -> None:
        self.status_text.value = message
        self.progress.value = progress


class AuthenticatedHermesSession:
    """Controla o login transitório de uma sessão Flet no navegador."""

    def __init__(self, page: ft.Page):
        self.page = page
        self.username = ft.TextField(
            label="Usuário",
            prefix_icon=ft.Icons.PERSON_OUTLINE,
            autofocus=True,
            width=360,
            on_submit=self._login,
        )
        self.password = ft.TextField(
            label="Senha",
            prefix_icon=ft.Icons.LOCK_OUTLINE,
            password=True,
            can_reveal_password=True,
            width=360,
            on_submit=self._login,
        )
        self.message = ft.Text("", color=RED, size=12, visible=False)
        self.login_button = ft.FilledButton(
            "Entrar",
            icon=ft.Icons.LOGIN,
            bgcolor=BLUE,
            color=ft.Colors.ON_PRIMARY,
            width=360,
            on_click=self._login,
        )
        self.theme_button = ft.IconButton(on_click=self._toggle_theme)

    # Configuração visual compartilhada pela tela de login e pelo painel.
    def start(self) -> None:
        self.page.title = "HERMES | Carmel Hotéis"
        self.page.window.icon = str(WINDOW_ICON_PATH)
        self.page.theme_mode = ft.ThemeMode.DARK
        configure_page_appearance(self.page)
        self.page.on_connect = self._on_connect
        self.page.on_disconnect = self._on_disconnect
        self.page.on_close = self._on_close
        self._render_login()

    def _sync_theme_button(self) -> None:
        dark_mode = self.page.theme_mode == ft.ThemeMode.DARK
        self.theme_button.icon = (
            ft.Icons.LIGHT_MODE if dark_mode else ft.Icons.DARK_MODE
        )
        self.theme_button.tooltip = (
            "Usar modo claro" if dark_mode else "Usar modo escuro"
        )

    def _toggle_theme(self, _event=None) -> None:
        self.page.theme_mode = next_theme_mode(self.page.theme_mode)
        self._sync_theme_button()
        self.page.update()

    def _client_key(self) -> str:
        return self.page.client_ip or f"session:{self.page.session.id}"

    def _is_authenticated(self) -> bool:
        return self.page.session.store.get(AUTHENTICATED_KEY) is True

    # Valida o arquivo htpasswd sem persistir usuário ou senha no navegador.
    def _login(self, _event=None) -> None:
        client_key = self._client_key()
        retry_after = LOGIN_ATTEMPT_LIMITER.retry_after(client_key)
        if retry_after:
            authentication_event("blocked")
            self._show_login_error(
                f"Muitas tentativas. Tente novamente em {retry_after} segundos."
            )
            return

        username = (self.username.value or "").strip()
        password = self.password.value or ""
        if not username or not password:
            self._show_login_error("Informe usuário e senha.")
            return

        try:
            authenticated = verify_credentials(HTPASSWD_PATH, username, password)
        except AuthenticationConfigurationError as error:
            LOGGER.exception("Falha na configuração da autenticação")
            authentication_event("configuration_error")
            self._show_login_error(str(error))
            return

        self.password.value = ""
        if not authenticated:
            retry_after = LOGIN_ATTEMPT_LIMITER.record_failure(client_key)
            LOGGER.warning("Login recusado para %s a partir de %s", username, client_key)
            authentication_event("rejected")
            message = "Usuário ou senha inválidos."
            if retry_after:
                message = (
                    f"Muitas tentativas. Tente novamente em {retry_after} segundos."
                )
            self._show_login_error(message)
            return

        LOGIN_ATTEMPT_LIMITER.record_success(client_key)
        self.page.session.store.set(AUTHENTICATED_KEY, True)
        LOGGER.info("Login autorizado para %s a partir de %s", username, client_key)
        authentication_event("authorized")
        self._render_application()

    def _show_login_error(self, message: str) -> None:
        self.message.value = message
        self.message.visible = True
        self.password.value = ""
        self.page.update()

    def _render_login(self) -> None:
        self.page.clean()
        self._sync_theme_button()
        self.message.value = ""
        self.message.visible = False
        self.page.add(
            ft.Container(
                content=ft.Column(
                    [
                        ft.Row(
                            [self.theme_button],
                            alignment=ft.MainAxisAlignment.END,
                        ),
                        ft.Container(
                            content=ft.Image(
                                src=CARMEL_WORDMARK_SOURCE,
                                width=210,
                                height=82,
                                fit=ft.BoxFit.CONTAIN,
                            ),
                            width=250,
                            height=104,
                            alignment=ft.Alignment.CENTER,
                            bgcolor="#E8E7E1",
                            border_radius=16,
                        ),
                        ft.Container(width=54, height=3, bgcolor=BLUE, border_radius=2),
                        ft.Text(
                            "HERMES",
                            size=31,
                            weight=ft.FontWeight.W_600,
                            style=ft.TextStyle(letter_spacing=2.4),
                        ),
                        ft.Text(
                            "CENTRAL DE AUTOMAÇÕES",
                            color=MUTED,
                            size=10,
                            weight=ft.FontWeight.W_600,
                            style=ft.TextStyle(letter_spacing=1.8),
                        ),
                        ft.Text(
                            "Acesso seguro aos processos contábeis",
                            color=MUTED,
                            size=12,
                        ),
                        ft.Container(height=6),
                        self.username,
                        self.password,
                        self.message,
                        self.login_button,
                    ],
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    spacing=11,
                    tight=True,
                ),
                width=470,
                padding=ft.Padding(left=44, top=32, right=44, bottom=44),
                bgcolor=CARD,
                border=ft.Border.all(1, BORDER),
                border_radius=24,
                shadow=ft.BoxShadow(
                    blur_radius=36,
                    color="#40000000",
                    offset=ft.Offset(0, 14),
                ),
            )
        )
        self.page.horizontal_alignment = ft.CrossAxisAlignment.CENTER
        self.page.vertical_alignment = ft.MainAxisAlignment.CENTER
        self.page.update()

    def _render_application(self) -> None:
        self.page.clean()
        self.page.horizontal_alignment = ft.CrossAxisAlignment.START
        self.page.vertical_alignment = ft.MainAxisAlignment.START
        HermesApp(self.page).build()

    # Qualquer perda da conexão invalida o login antes de uma reconexão.
    def _clear_authentication(self) -> None:
        store = self.page.session.store
        if store.contains_key(AUTHENTICATED_KEY):
            store.remove(AUTHENTICATED_KEY)

    def _on_disconnect(self, _event=None) -> None:
        self._clear_authentication()

    def _on_close(self, _event=None) -> None:
        self._clear_authentication()

    def _on_connect(self, _event=None) -> None:
        if not self._is_authenticated():
            self._render_login()


def main(page: ft.Page) -> None:
    AuthenticatedHermesSession(page).start()
