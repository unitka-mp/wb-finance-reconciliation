#!/usr/bin/env python3
"""Разбор и сверка еженедельных финансовых отчётов Wildberries (XLSX и поля API).

Объединяет одну или несколько выгрузок детализации реализации WB, удаляет
дубликаты строк по rrd_id (или составному ключу), строит сводку по SKU,
выделяет штрафы/удержания за габариты и операции на стыке недель по Srid.
"""

from __future__ import annotations

import argparse
import csv
import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    'sa_name': ('артикул поставщика', 'sa_name'),
    'nm_id': ('код номенклатуры', 'nm_id', 'nmid'),
    'oper_name': ('обоснование для оплаты', 'supplier_oper_name', 'supplieropername'),
    'ppvz_for_pay': (
        'к перечислению продавцу за реализованный товар',
        'ppvz_for_pay',
        'ppvzforpay',
    ),
    'delivery_rub': ('услуги по доставке товара покупателю', 'delivery_rub', 'deliveryrub'),
    'penalty': ('общая сумма штрафов', 'penalty'),
    'storage_fee': ('хранение', 'storage_fee', 'storagefee'),
    'deduction': ('прочие удержания/выплаты', 'прочие удержания и выплаты', 'удержания', 'deduction'),
    'acceptance': ('платная приёмка', 'платная приемка', 'платное размещение', 'acceptance'),
    'bonus_type_name': (
        'виды логистики, штрафов и корректировок вв',
        'виды доставок, штрафов и корректировок вв',
        'bonus_type_name',
        'bonustypename',
    ),
    'srid': ('srid',),
    'report_id': ('номер отчёта', 'номер отчета', 'realizationreport_id', 'reportid'),
    'rrd_id': ('номер строки', 'rrd_id', 'rrdid'),
    'quantity': ('кол-во', 'количество', 'quantity'),
}


@dataclass(frozen=True)
class DetailRow:
    sa_name: str
    nm_id: str
    oper_name: str
    ppvz_for_pay: float
    delivery_rub: float
    penalty: float
    storage_fee: float
    deduction: float
    acceptance: float
    bonus_type_name: str
    srid: str
    report_id: str
    rrd_id: str
    quantity: int

    @property
    def is_sale(self) -> bool:
        op = self.oper_name.lower()
        return 'продаж' in op or op == 'sale'

    @property
    def is_return(self) -> bool:
        op = self.oper_name.lower()
        return 'возврат' in op or op == 'return'

    @property
    def is_penalty_row(self) -> bool:
        text = f'{self.oper_name} {self.bonus_type_name}'.lower()
        return (
            self.penalty != 0
            or self.deduction != 0
            or 'штраф' in text
            or 'габарит' in text
            or 'удержан' in text
        )

    @property
    def is_dimension_penalty(self) -> bool:
        text = f'{self.oper_name} {self.bonus_type_name}'.lower()
        return 'габарит' in text or 'обмер' in text

    def content_signature(self) -> tuple:
        return (
            self.report_id,
            self.srid,
            self.sa_name,
            self.oper_name,
            round(self.ppvz_for_pay, 2),
            round(self.delivery_rub, 2),
            round(self.penalty, 2),
            round(self.storage_fee, 2),
            round(self.deduction, 2),
            round(self.acceptance, 2),
            self.quantity,
        )

    def dedup_key(self) -> tuple:
        if self.rrd_id and self.rrd_id != '0':
            return ('rrd_id', self.rrd_id)
        return ('composite', *self.content_signature())


def normalize_header(value: object) -> str:
    if value is None:
        return ''
    return re.sub(r'\s+', ' ', str(value).strip().lower())


def to_float(value: object) -> float:
    if value is None or value == '':
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = str(value).strip().replace('\u00a0', '').replace(' ', '').replace(',', '.')
    if not cleaned:
        return 0.0
    return float(cleaned)


def to_int(value: object) -> int:
    if value is None or value == '':
        return 0
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return int(round(value))
    return int(round(to_float(value)))


def to_str(value: object) -> str:
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def map_headers(raw_headers: Iterable[object]) -> dict[str, int]:
    normalized = [normalize_header(item) for item in raw_headers]
    mapping: dict[str, int] = {}
    for canonical, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                mapping[canonical] = normalized.index(alias)
                break
    return mapping


def read_wb_xlsx(path: Path, sheet_name: str | None = None) -> list[DetailRow]:
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[sheet_name] if sheet_name else wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_map: dict[str, int] | None = None
        for row in rows_iter:
            candidate = map_headers(row)
            if 'oper_name' in candidate and ('sa_name' in candidate or 'ppvz_for_pay' in candidate):
                header_map = candidate
                break
        if header_map is None:
            raise ValueError(f'Не удалось найти заголовки детализации WB в файле: {path}')

        def cell(row_tuple: tuple[object, ...], key: str) -> object:
            idx = header_map.get(key)
            if idx is None or idx >= len(row_tuple):
                return None
            return row_tuple[idx]

        parsed: list[DetailRow] = []
        for row in rows_iter:
            sa_name = to_str(cell(row, 'sa_name'))
            oper_name = to_str(cell(row, 'oper_name'))
            ppvz = to_float(cell(row, 'ppvz_for_pay'))
            delivery = to_float(cell(row, 'delivery_rub'))
            penalty = to_float(cell(row, 'penalty'))
            storage = to_float(cell(row, 'storage_fee'))
            deduction = to_float(cell(row, 'deduction'))
            acceptance = to_float(cell(row, 'acceptance'))
            if not oper_name and not sa_name and all(v == 0.0 for v in (ppvz, delivery, penalty, storage, deduction, acceptance)):
                continue
            parsed.append(
                DetailRow(
                    sa_name=sa_name or '(без артикула)',
                    nm_id=to_str(cell(row, 'nm_id')),
                    oper_name=oper_name,
                    ppvz_for_pay=ppvz,
                    delivery_rub=delivery,
                    penalty=penalty,
                    storage_fee=storage,
                    deduction=deduction,
                    acceptance=acceptance,
                    bonus_type_name=to_str(cell(row, 'bonus_type_name')),
                    srid=to_str(cell(row, 'srid')),
                    report_id=to_str(cell(row, 'report_id')),
                    rrd_id=to_str(cell(row, 'rrd_id')),
                    quantity=to_int(cell(row, 'quantity')),
                )
            )
        return parsed
    finally:
        wb.close()


def load_costs_csv(path: Path) -> dict[str, float]:
    costs: dict[str, float] = {}
    with path.open('r', encoding='utf-8-sig', newline='') as handle:
        sample = handle.read(2048)
        handle.seek(0)
        delimiter = ';' if sample.count(';') > sample.count(',') else ','
        reader = csv.DictReader(handle, delimiter=delimiter)
        for row in reader:
            normalized = {normalize_header(k): v for k, v in row.items() if k}
            sku = to_str(normalized.get('sa_name') or normalized.get('артикул') or normalized.get('артикул поставщика'))
            cost = normalized.get('unit_cost') or normalized.get('себестоимость')
            if sku and cost is not None:
                costs[sku] = to_float(cost)
    return costs


def deduplicate_rows_with_diagnostics(rows: Iterable[DetailRow]) -> tuple[list[DetailRow], int, list[dict]]:
    seen_rrd: dict[str, set[tuple]] = {}
    seen_composite: set[tuple] = set()
    unique: list[DetailRow] = []
    duplicates = 0
    rrd_collision_rows: list[dict] = []
    for row in rows:
        sig = row.content_signature()
        if row.rrd_id and row.rrd_id != '0':
            bucket = seen_rrd.get(row.rrd_id)
            if bucket is None:
                seen_rrd[row.rrd_id] = {sig}
                unique.append(row)
            elif sig in bucket:
                duplicates += 1
            else:
                # Защита от потери строк при округлении rrd_id (>15 цифр) в Excel/числовых форматах
                bucket.add(sig)
                unique.append(row)
                rrd_collision_rows.append(
                    {
                        'rrd_id': row.rrd_id,
                        'report_id': row.report_id,
                        'srid': row.srid,
                        'sa_name': row.sa_name,
                        'oper_name': row.oper_name,
                        'ppvz_for_pay': round(row.ppvz_for_pay, 2),
                        'note': 'Совпал rrd_id при разных Srid/суммах (возможно округление >15 цифр в Excel) — строка сохранена',
                    }
                )
            continue

        key = ('composite', *sig)
        if key in seen_composite:
            duplicates += 1
            continue
        seen_composite.add(key)
        unique.append(row)
    return unique, duplicates, rrd_collision_rows


def deduplicate_rows(rows: Iterable[DetailRow]) -> tuple[list[DetailRow], int]:
    unique, duplicates, _ = deduplicate_rows_with_diagnostics(rows)
    return unique, duplicates


def reconcile_rows(rows: Iterable[DetailRow], unit_costs: dict[str, float] | None = None) -> dict:
    unique_rows, duplicate_count, rrd_collision_rows = deduplicate_rows_with_diagnostics(rows)
    unit_costs = unit_costs or {}

    sku_buckets: dict[str, dict] = defaultdict(
        lambda: {
            'sa_name': '',
            'nm_ids': set(),
            'sales_qty': 0,
            'return_qty': 0,
            'sales_payout': 0.0,
            'returns_payout': 0.0,
            'logistics': 0.0,
            'storage': 0.0,
            'penalties': 0.0,
            'deductions': 0.0,
            'acceptance': 0.0,
        }
    )

    sale_srids = {row.srid for row in unique_rows if row.srid and row.is_sale}
    penalty_rows: list[dict] = []
    cross_week_rows: list[dict] = []
    unclassified_ppvz_rows: list[dict] = []

    for row in unique_rows:
        bucket = sku_buckets[row.sa_name]
        bucket['sa_name'] = row.sa_name
        if row.nm_id:
            bucket['nm_ids'].add(row.nm_id)
        if row.is_sale:
            bucket['sales_qty'] += row.quantity or 1
            bucket['sales_payout'] += row.ppvz_for_pay
        elif row.is_return:
            bucket['return_qty'] += row.quantity or 1
            bucket['returns_payout'] += abs(row.ppvz_for_pay)
        elif abs(row.ppvz_for_pay) > 1e-6:
            unclassified_ppvz_rows.append(
                {
                    'report_id': row.report_id,
                    'sa_name': row.sa_name,
                    'nm_id': row.nm_id,
                    'srid': row.srid,
                    'oper_name': row.oper_name,
                    'ppvz_for_pay': round(row.ppvz_for_pay, 2),
                }
            )

        bucket['logistics'] += row.delivery_rub
        bucket['storage'] += row.storage_fee
        bucket['penalties'] += row.penalty
        bucket['deductions'] += row.deduction
        bucket['acceptance'] += row.acceptance

        if row.is_penalty_row:
            if row.is_dimension_penalty:
                note = 'Проверить фото обмера в ЛК WB (срок оспаривания — 7 дней)'
            elif row.penalty == 0 and row.deduction != 0:
                note = 'Проверить основание прочего удержания/выплаты в деталях отчёта'
            else:
                note = 'Проверить основание удержания в деталях отчёта'
            penalty_rows.append(
                {
                    'report_id': row.report_id,
                    'sa_name': row.sa_name,
                    'nm_id': row.nm_id,
                    'srid': row.srid,
                    'oper_name': row.oper_name,
                    'bonus_type_name': row.bonus_type_name,
                    'penalty': round(row.penalty, 2),
                    'deduction': round(row.deduction, 2),
                    'note': note,
                }
            )

        if row.srid and (row.is_return or row.delivery_rub > 0) and row.srid not in sale_srids:
            cross_week_rows.append(
                {
                    'report_id': row.report_id,
                    'srid': row.srid,
                    'sa_name': row.sa_name,
                    'oper_name': row.oper_name,
                    'ppvz_for_pay': round(row.ppvz_for_pay, 2),
                    'delivery_rub': round(row.delivery_rub, 2),
                    'note': 'Продажа по этому Srid не попала в текущий пакет — вероятный переход между неделями',
                }
            )

    sku_summary: list[dict] = []
    for sa_name in sorted(sku_buckets):
        item = sku_buckets[sa_name]
        net_payout = (
            item['sales_payout']
            - item['returns_payout']
            - item['logistics']
            - item['storage']
            - item['penalties']
            - item['deductions']
            - item['acceptance']
        )
        net_units = max(0, item['sales_qty'] - item['return_qty'])
        unit_cost = unit_costs.get(sa_name)
        cogs = round(unit_cost * net_units, 2) if unit_cost is not None else None
        gross_margin = round(net_payout - cogs, 2) if cogs is not None else None
        sku_summary.append(
            {
                'sa_name': sa_name,
                'nm_id': ', '.join(sorted(item['nm_ids'])),
                'sales_qty': item['sales_qty'],
                'return_qty': item['return_qty'],
                'sales_payout': round(item['sales_payout'], 2),
                'returns_payout': round(item['returns_payout'], 2),
                'logistics': round(item['logistics'], 2),
                'storage': round(item['storage'], 2),
                'penalties': round(item['penalties'], 2),
                'deductions': round(item['deductions'], 2),
                'acceptance': round(item['acceptance'], 2),
                'net_payout': round(net_payout, 2),
                'cogs': cogs,
                'gross_margin': gross_margin,
            }
        )

    totals = {
        'rows_unique': len(unique_rows),
        'rows_duplicates_removed': duplicate_count,
        'sku_count': len(sku_summary),
        'sales_qty': sum(r['sales_qty'] for r in sku_summary),
        'return_qty': sum(r['return_qty'] for r in sku_summary),
        'sales_payout': round(sum(r['sales_payout'] for r in sku_summary), 2),
        'returns_payout': round(sum(r['returns_payout'] for r in sku_summary), 2),
        'logistics': round(sum(r['logistics'] for r in sku_summary), 2),
        'storage': round(sum(r['storage'] for r in sku_summary), 2),
        'penalties': round(sum(r['penalties'] for r in sku_summary), 2),
        'deductions': round(sum(r['deductions'] for r in sku_summary), 2),
        'acceptance': round(sum(r['acceptance'] for r in sku_summary), 2),
        'net_payout': round(sum(r['net_payout'] for r in sku_summary), 2),
        'penalty_rows_count': len(penalty_rows),
        'cross_week_srid_count': len(cross_week_rows),
    }
    raw_logistics = round(sum(r.delivery_rub for r in unique_rows), 2)
    raw_storage = round(sum(r.storage_fee for r in unique_rows), 2)
    raw_penalties = round(sum(r.penalty for r in unique_rows), 2)
    raw_deductions = round(sum(r.deduction for r in unique_rows), 2)
    raw_acceptance = round(sum(r.acceptance for r in unique_rows), 2)
    unclassified_ppvz_total = round(
        sum(r.ppvz_for_pay for r in unique_rows if not r.is_sale and not r.is_return),
        2,
    )
    logistics_diff = round(raw_logistics - totals['logistics'], 2)
    storage_diff = round(raw_storage - totals['storage'], 2)
    penalties_diff = round(raw_penalties - totals['penalties'], 2)
    deductions_diff = round(raw_deductions - totals['deductions'], 2)
    acceptance_diff = round(raw_acceptance - totals['acceptance'], 2)
    control_balance = {
        'no_sku_rows_count': sum(1 for r in unique_rows if r.sa_name == '(без артикула)'),
        'rrd_id_collisions_count': len(rrd_collision_rows),
        'unclassified_ppvz_rows_count': len(unclassified_ppvz_rows),
        'unclassified_ppvz_total': unclassified_ppvz_total,
        'logistics_diff': logistics_diff,
        'storage_diff': storage_diff,
        'penalties_diff': penalties_diff,
        'deductions_diff': deductions_diff,
        'acceptance_diff': acceptance_diff,
        'all_columns_balanced': all(
            v == 0.0
            for v in (
                logistics_diff,
                storage_diff,
                penalties_diff,
                deductions_diff,
                acceptance_diff,
                unclassified_ppvz_total,
            )
        ),
    }
    return {
        'sku_summary': sku_summary,
        'penalty_rows': penalty_rows,
        'cross_week_rows': cross_week_rows,
        'unclassified_ppvz_rows': unclassified_ppvz_rows,
        'rrd_collision_rows': rrd_collision_rows,
        'totals': totals,
        'control_balance': control_balance,
    }


def _style_sheet(ws, money_cols: set[int]) -> None:
    header_fill = PatternFill(start_color='EFE7F1', end_color='EFE7F1', fill_type='solid')
    header_font = Font(bold=True, color='351737')
    ws.freeze_panes = 'A2'
    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    for row_idx in range(2, ws.max_row + 1):
        for col_idx in money_cols:
            c = ws.cell(row=row_idx, column=col_idx)
            if isinstance(c.value, (int, float)):
                c.number_format = '#,##0.00" ₽"'

    for col_idx in range(1, ws.max_column + 1):
        max_len = max((len(str(ws.cell(row=r, column=col_idx).value or '')) for r in range(1, ws.max_row + 1)), default=10)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 46)


def write_report_xlsx(result: dict, output_path: Path, include_cost: bool = False) -> None:
    wb = Workbook()
    wb.properties.creator = 'Unitka (rasputaem.ru)'

    ws_sku = wb.active
    ws_sku.title = 'Сводка_по_SKU'
    headers = [
        'Артикул поставщика',
        'Код номенклатуры',
        'Продажи, шт',
        'Возвраты, шт',
        'К перечислению (продажи)',
        'К перечислению (возвраты)',
        'Логистика',
        'Хранение',
        'Штрафы',
        'Прочие удержания',
        'Платная приёмка',
        'Итого к оплате',
    ]
    if include_cost:
        headers.extend(['Себестоимость партии', 'Валовая прибыль'])
    ws_sku.append(headers)

    for item in result['sku_summary']:
        row = [
            item['sa_name'],
            item['nm_id'],
            item['sales_qty'],
            item['return_qty'],
            item['sales_payout'],
            item['returns_payout'],
            item['logistics'],
            item['storage'],
            item['penalties'],
            item['deductions'],
            item['acceptance'],
            item['net_payout'],
        ]
        if include_cost:
            row.extend([item['cogs'], item['gross_margin']])
        ws_sku.append(row)

    totals = result['totals']
    total_row = [
        'ИТОГО',
        '',
        totals['sales_qty'],
        totals['return_qty'],
        totals['sales_payout'],
        totals['returns_payout'],
        totals['logistics'],
        totals['storage'],
        totals['penalties'],
        totals['deductions'],
        totals['acceptance'],
        totals['net_payout'],
    ]
    if include_cost:
        cogs_sum = round(sum((r['cogs'] or 0.0) for r in result['sku_summary']), 2)
        margin_sum = round(sum((r['gross_margin'] or 0.0) for r in result['sku_summary']), 2)
        total_row.extend([cogs_sum, margin_sum])
    ws_sku.append(total_row)
    for col_idx in range(1, len(total_row) + 1):
        ws_sku.cell(row=ws_sku.max_row, column=col_idx).font = Font(bold=True)

    money_cols = set(range(5, len(headers) + 1))
    _style_sheet(ws_sku, money_cols)
    sku_brand_cell = ws_sku.cell(
        row=ws_sku.max_row + 2,
        column=1,
        value='Собрано инструментом Unitka — бесплатные калькуляторы и автосверка: rasputaem.ru/tools/',
    )
    sku_brand_cell.hyperlink = 'https://rasputaem.ru/tools/?utm_source=python_report&utm_medium=tool&utm_campaign=wb_reconciliation'
    sku_brand_cell.font = Font(size=10, italic=True, color='5038A6', underline='single')

    ws_pen = wb.create_sheet('Удержания_и_штрафы')
    ws_pen.append([
        'Номер отчёта',
        'Артикул поставщика',
        'Код номенклатуры',
        'Srid',
        'Обоснование для оплаты',
        'Виды доставок/штрафов',
        'Сумма штрафа',
        'Прочие удержания',
        'Комментарий',
    ])
    for row in result['penalty_rows']:
        ws_pen.append([
            row['report_id'],
            row['sa_name'],
            row['nm_id'],
            row['srid'],
            row['oper_name'],
            row['bonus_type_name'],
            row['penalty'],
            row['deduction'],
            row['note'],
        ])
    _style_sheet(ws_pen, {7, 8})

    ws_srid = wb.create_sheet('Стыки_недель_SRID')
    ws_srid.append([
        'Номер отчёта',
        'Srid',
        'Артикул поставщика',
        'Обоснование для оплаты',
        'К перечислению',
        'Логистика',
        'Пояснение',
    ])
    for row in result['cross_week_rows']:
        ws_srid.append([
            row['report_id'],
            row['srid'],
            row['sa_name'],
            row['oper_name'],
            row['ppvz_for_pay'],
            row['delivery_rub'],
            row['note'],
        ])
    _style_sheet(ws_srid, {5, 6})

    ws_tot = wb.create_sheet('Итоги_сверки')
    ws_tot.append(['Показатель', 'Значение'])
    summary_pairs = [
        ('Уникальных строк обработано', totals['rows_unique']),
        ('Дубликатов удалено', totals['rows_duplicates_removed']),
        ('Уникальных SKU', totals['sku_count']),
        ('К перечислению по продажам', totals['sales_payout']),
        ('К перечислению по возвратам (вычитаем)', totals['returns_payout']),
        ('Логистика', totals['logistics']),
        ('Хранение', totals['storage']),
        ('Штрафы', totals['penalties']),
        ('Прочие удержания', totals['deductions']),
        ('Платная приёмка', totals['acceptance']),
        ('Итого к оплате', totals['net_payout']),
        ('Строк со штрафами/габаритами', totals['penalty_rows_count']),
        ('Операций на стыке недель (Srid без продажи)', totals['cross_week_srid_count']),
    ]
    for label, value in summary_pairs:
        ws_tot.append([label, value])

    control = result['control_balance']
    ws_tot.append(['', ''])
    header_ctrl_row = ws_tot.max_row + 1
    ws_tot.append(['Контрольный баланс по сырым столбцам файла', ''])
    ws_tot.cell(row=header_ctrl_row, column=1).font = Font(bold=True, color='351737')
    control_pairs = [
        ('Строк без артикула (вынесены в «(без артикула)»)', control['no_sku_rows_count']),
        ('Коллизий rrd_id (сохранены — проверьте формат «Текст» для ID >15 цифр)', control['rrd_id_collisions_count']),
        ('Нераспознанных строк «К перечислению» (не Продажа/Возврат), шт', control['unclassified_ppvz_rows_count']),
        ('Сумма нераспознанных строк «К перечислению»', control['unclassified_ppvz_total']),
        ('Контроль Логистика (файл − сводка по SKU)', control['logistics_diff']),
        ('Контроль Хранение (файл − сводка по SKU)', control['storage_diff']),
        ('Контроль Штрафы (файл − сводка по SKU)', control['penalties_diff']),
        ('Контроль Прочие удержания (файл − сводка по SKU)', control['deductions_diff']),
        ('Контроль Платная приёмка (файл − сводка по SKU)', control['acceptance_diff']),
        (
            'Статус контрольного баланса',
            'ВНИМАНИЕ: проверьте нераспознанные строки / расхождения'
            if not control['all_columns_balanced']
            else (
                'ВНИМАНИЕ: обнаружены коллизии rrd_id (строки сохранены, проверьте формат ID)'
                if control['rrd_id_collisions_count'] > 0
                else 'OK (расхождений нет)'
            ),
        ),
    ]
    money_ctrl_start = header_ctrl_row + 4
    for label, value in control_pairs:
        ws_tot.append([label, value])
    _style_sheet(ws_tot, set())
    for row_idx in range(5, 13):
        ws_tot.cell(row=row_idx, column=2).number_format = '#,##0.00" ₽"'
    for row_idx in range(money_ctrl_start, money_ctrl_start + 6):
        ws_tot.cell(row=row_idx, column=2).number_format = '#,##0.00" ₽"'
    ws_tot.cell(row=ws_tot.max_row, column=2).font = Font(bold=True)
    tot_brand_cell = ws_tot.cell(
        row=ws_tot.max_row + 2,
        column=1,
        value='Собрано инструментом Unitka — бесплатные калькуляторы и автосверка: rasputaem.ru/tools/',
    )
    tot_brand_cell.hyperlink = 'https://rasputaem.ru/tools/?utm_source=python_report&utm_medium=tool&utm_campaign=wb_reconciliation'
    tot_brand_cell.font = Font(size=10, italic=True, color='5038A6', underline='single')

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description='Разбор и сверка еженедельной детализации Wildberries по SKU.'
    )
    parser.add_argument('inputs', nargs='+', type=Path, help='Один или несколько XLSX-файлов детализации WB')
    parser.add_argument('-o', '--output', type=Path, default=Path('wb-reconciliation.xlsx'), help='Путь к итоговому XLSX')
    parser.add_argument('--sheet', type=str, default=None, help='Имя листа (по умолчанию активный лист)')
    parser.add_argument('--cost', type=Path, default=None, help='CSV с себестоимостью (sa_name,unit_cost)')
    args = parser.parse_args(argv)

    all_rows: list[DetailRow] = []
    for path in args.inputs:
        all_rows.extend(read_wb_xlsx(path, sheet_name=args.sheet))

    costs = load_costs_csv(args.cost) if args.cost else None
    result = reconcile_rows(all_rows, unit_costs=costs)
    write_report_xlsx(result, args.output, include_cost=bool(args.cost))

    totals = result['totals']
    print(f"Готово: {args.output}")
    print(
        f"Строк: {totals['rows_unique']} (удалено дубликатов: {totals['rows_duplicates_removed']}), "
        f"SKU: {totals['sku_count']}, итого к оплате: {totals['net_payout']:.2f} ₽"
    )
    print(
        f"Штрафов/удержаний: {totals['penalty_rows_count']}, "
        f"стыков недель по Srid: {totals['cross_week_srid_count']}"
    )
    control = result['control_balance']
    status_label = (
        'OK'
        if control['all_columns_balanced'] and control['rrd_id_collisions_count'] == 0
        else 'ВНИМАНИЕ'
    )
    print(
        f"Контрольный баланс: {status_label} "
        f"(без артикула: {control['no_sku_rows_count']}, "
        f"коллизий rrd_id: {control['rrd_id_collisions_count']}, "
        f"нераспознанных «К перечислению»: {control['unclassified_ppvz_rows_count']})"
    )
    print('Бесплатные калькуляторы и настройка под ваш кабинет: https://rasputaem.ru/tools/')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
