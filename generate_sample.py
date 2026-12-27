#!/usr/bin/env python3
"""Генерирует обезличенный пример выгрузки WB и готовый шаблон сверки для сайта Unitka."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADERS = [
    'Номер отчёта',
    'Номер строки',
    'Srid',
    'Артикул поставщика',
    'Код номенклатуры',
    'Обоснование для оплаты',
    'Кол-во',
    'К перечислению продавцу за реализованный товар',
    'Услуги по доставке товара покупателю',
    'Хранение',
    'Общая сумма штрафов',
    'Прочие удержания/выплаты',
    'Платная приёмка',
    'Виды логистики, штрафов и корректировок ВВ',
]

DEMO_ROWS = [
    [2489101, 1001, 'srid-demo-001', 'ORG-CASE-01', 19402011, 'Продажа', 1, 1420.00, 0.00, 0.00, 0.00, 0.00, 0.00, 'Продажа по заказу'],
    [2489101, 1002, 'srid-demo-001', 'ORG-CASE-01', 19402011, 'Логистика', 0, 0.00, 92.50, 0.00, 0.00, 0.00, 0.00, 'К клиенту при продаже'],
    [2489101, 1003, 'srid-demo-002', 'ORG-CASE-01', 19402011, 'Продажа', 2, 2840.00, 0.00, 0.00, 0.00, 0.00, 0.00, 'Продажа по заказу'],
    [2489101, 1004, 'srid-demo-002', 'ORG-CASE-01', 19402011, 'Логистика', 0, 0.00, 185.00, 0.00, 0.00, 0.00, 0.00, 'К клиенту при продаже'],
    [2489101, 1005, 'srid-prev-089', 'ORG-CASE-01', 19402011, 'Возврат', 1, 1420.00, 50.00, 0.00, 0.00, 0.00, 0.00, 'Возврат от покупателя (стык прошлой недели)'],
    [2489101, 1006, 'srid-demo-003', 'THRM-BOTTLE-05', 22819044, 'Продажа', 1, 980.00, 0.00, 0.00, 0.00, 0.00, 0.00, 'Продажа по заказу'],
    [2489101, 1007, 'srid-demo-003', 'THRM-BOTTLE-05', 22819044, 'Логистика', 0, 0.00, 74.00, 0.00, 0.00, 0.00, 0.00, 'К клиенту при продаже'],
    [2489101, 1008, 'srid-demo-004', 'THRM-BOTTLE-05', 22819044, 'Штраф за занижение габаритов', 0, 0.00, 0.00, 0.00, 450.00, 0.00, 0.00, 'Штраф за занижение фактических габаритов упаковки'],
    [2489101, 1009, 'srid-demo-005', 'LED-DESK-02', 30914502, 'Продажа', 1, 2150.00, 0.00, 0.00, 0.00, 0.00, 0.00, 'Продажа по заказу'],
    [2489101, 1010, 'srid-demo-005', 'LED-DESK-02', 30914502, 'Логистика', 0, 0.00, 118.00, 0.00, 0.00, 0.00, 0.00, 'К клиенту при продаже'],
    [2489101, 1011, '', 'LED-DESK-02', 30914502, 'Хранение', 0, 0.00, 0.00, 145.00, 0.00, 0.00, 0.00, 'Платное хранение за неделю'],
    [2489101, 1012, '', 'ORG-CASE-01', 19402011, 'Платная приёмка', 0, 0.00, 0.00, 0.00, 0.00, 0.00, 120.00, 'Платная приёмка поставки'],
    [2489101, 1013, '', 'THRM-BOTTLE-05', 22819044, 'Прочие удержания', 0, 0.00, 0.00, 0.00, 0.00, 85.00, 0.00, 'Корректировка за расхождение упаковки'],
    [2489101, 1014, 'srid-prev-091', 'LED-DESK-02', 30914502, 'Логистика', 0, 0.00, 65.00, 0.00, 0.00, 0.00, 0.00, 'Обратная доставка невыкупа прошлой недели'],
]


def build_sample_detail_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Детализация_WB'
    ws.append(HEADERS)
    for row in DEMO_ROWS:
        ws.append(row)
    # Добавляем 1 дублирующую строку с тем же Номером строки (rrd_id=1001) для демонстрации дедупликации.
    ws.append(DEMO_ROWS[0])
    ws.freeze_panes = 'A2'
    for col_idx in range(1, len(HEADERS) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 22
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def build_public_template_xlsx(path: Path) -> None:
    wb = Workbook()
    wb.properties.creator = 'Unitka (rasputaem.ru)'
    wb.properties.title = 'Шаблон сверки еженедельного отчёта Wildberries — Unitka'
    header_fill = PatternFill(start_color='EFE7F1', end_color='EFE7F1', fill_type='solid')
    header_font = Font(bold=True, color='351737')

    ws_det = wb.active
    ws_det.title = 'Детализация_WB'
    ws_det.append(HEADERS)
    for row in DEMO_ROWS:
        ws_det.append(row)
    ws_det.freeze_panes = 'A2'
    for col_idx in range(1, len(HEADERS) + 1):
        c = ws_det.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        ws_det.column_dimensions[get_column_letter(col_idx)].width = 22

    ws_sum = wb.create_sheet('Сводка_по_SKU')
    sum_headers = [
        'Артикул поставщика',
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
    ws_sum.append(sum_headers)
    skus = sorted({row[3] for row in DEMO_ROWS})
    for row_idx, sku in enumerate(skus, start=2):
        ws_sum.append([
            sku,
            f'=SUMIFS(Детализация_WB!$G$2:$G$5000, Детализация_WB!$D$2:$D$5000, A{row_idx}, Детализация_WB!$F$2:$F$5000, "*Продаж*")',
            f'=SUMIFS(Детализация_WB!$G$2:$G$5000, Детализация_WB!$D$2:$D$5000, A{row_idx}, Детализация_WB!$F$2:$F$5000, "*Возврат*")',
            f'=SUMIFS(Детализация_WB!$H$2:$H$5000, Детализация_WB!$D$2:$D$5000, A{row_idx}, Детализация_WB!$F$2:$F$5000, "*Продаж*")',
            f'=SUMIFS(Детализация_WB!$H$2:$H$5000, Детализация_WB!$D$2:$D$5000, A{row_idx}, Детализация_WB!$F$2:$F$5000, "*Возврат*")',
            f'=SUMIFS(Детализация_WB!$I$2:$I$5000, Детализация_WB!$D$2:$D$5000, A{row_idx})',
            f'=SUMIFS(Детализация_WB!$J$2:$J$5000, Детализация_WB!$D$2:$D$5000, A{row_idx})',
            f'=SUMIFS(Детализация_WB!$K$2:$K$5000, Детализация_WB!$D$2:$D$5000, A{row_idx})',
            f'=SUMIFS(Детализация_WB!$L$2:$L$5000, Детализация_WB!$D$2:$D$5000, A{row_idx})',
            f'=SUMIFS(Детализация_WB!$M$2:$M$5000, Детализация_WB!$D$2:$D$5000, A{row_idx})',
            f'=D{row_idx}-E{row_idx}-F{row_idx}-G{row_idx}-H{row_idx}-I{row_idx}-J{row_idx}',
        ])

    last_sku_row = 1 + len(skus)
    total_row_idx = last_sku_row + 1
    ws_sum.append([
        'ИТОГО',
        f'=SUM(B2:B{last_sku_row})',
        f'=SUM(C2:C{last_sku_row})',
        f'=SUM(D2:D{last_sku_row})',
        f'=SUM(E2:E{last_sku_row})',
        f'=SUM(F2:F{last_sku_row})',
        f'=SUM(G2:G{last_sku_row})',
        f'=SUM(H2:H{last_sku_row})',
        f'=SUM(I2:I{last_sku_row})',
        f'=SUM(J2:J{last_sku_row})',
        f'=SUM(K2:K{last_sku_row})',
    ])
    for col_idx in range(1, len(sum_headers) + 1):
        head_cell = ws_sum.cell(row=1, column=col_idx)
        head_cell.fill = header_fill
        head_cell.font = header_font
        ws_sum.cell(row=total_row_idx, column=col_idx).font = Font(bold=True)
        ws_sum.column_dimensions[get_column_letter(col_idx)].width = 21

    for r in range(2, total_row_idx + 1):
        for c_idx in range(4, 12):
            ws_sum.cell(row=r, column=c_idx).number_format = '#,##0.00" ₽"'

    raw_row_idx = total_row_idx + 1
    ws_sum.append([
        'ИТОГО по файлу целиком (сырые столбцы)',
        '',
        '',
        '=SUMIFS(Детализация_WB!$H$2:$H$5000, Детализация_WB!$F$2:$F$5000, "*Продаж*")',
        '=SUMIFS(Детализация_WB!$H$2:$H$5000, Детализация_WB!$F$2:$F$5000, "*Возврат*")',
        '=SUM(Детализация_WB!$I$2:$I$5000)',
        '=SUM(Детализация_WB!$J$2:$J$5000)',
        '=SUM(Детализация_WB!$K$2:$K$5000)',
        '=SUM(Детализация_WB!$L$2:$L$5000)',
        '=SUM(Детализация_WB!$M$2:$M$5000)',
        f'=D{raw_row_idx}-E{raw_row_idx}-F{raw_row_idx}-G{raw_row_idx}-H{raw_row_idx}-I{raw_row_idx}-J{raw_row_idx}',
    ])

    diff_row_idx = total_row_idx + 2
    diff_fill = PatternFill(start_color='FAF6EF', end_color='FAF6EF', fill_type='solid')
    ws_sum.append([
        'Контроль расхождения (Файл − Сводка по SKU, д.б. 0)',
        '',
        '',
        f'=D{raw_row_idx}-D{total_row_idx}',
        f'=E{raw_row_idx}-E{total_row_idx}',
        f'=F{raw_row_idx}-F{total_row_idx}',
        f'=G{raw_row_idx}-G{total_row_idx}',
        f'=H{raw_row_idx}-H{total_row_idx}',
        f'=I{raw_row_idx}-I{total_row_idx}',
        f'=J{raw_row_idx}-J{total_row_idx}',
        f'=K{raw_row_idx}-K{total_row_idx}',
    ])
    for col_idx in range(1, len(sum_headers) + 1):
        ws_sum.cell(row=raw_row_idx, column=col_idx).font = Font(bold=True)
        diff_cell = ws_sum.cell(row=diff_row_idx, column=col_idx)
        diff_cell.font = Font(bold=True)
        diff_cell.fill = diff_fill
    for r in (raw_row_idx, diff_row_idx):
        for c_idx in range(4, 12):
            ws_sum.cell(row=r, column=c_idx).number_format = '#,##0.00" ₽"'

    unclass_row = diff_row_idx + 2
    ws_sum.cell(
        row=unclass_row,
        column=1,
        value='Нераспознанные строки «К перечислению» (не Продажа/Возврат, д.б. 0)',
    ).font = Font(bold=True)
    ws_sum.cell(
        row=unclass_row,
        column=2,
        value=f'=SUM(Детализация_WB!$H$2:$H$5000)-D{raw_row_idx}-E{raw_row_idx}',
    ).number_format = '#,##0.00" ₽"'

    check_row = unclass_row + 2
    ws_sum.cell(row=check_row, column=1, value='Итого к оплате из сводки ЛК WB (введите вручную)').font = Font(bold=True)
    ws_sum.cell(row=check_row, column=2, value=4585.50).number_format = '#,##0.00" ₽"'
    ws_sum.cell(row=check_row + 1, column=1, value='Расхождение (Сводка ЛК WB минус ИТОГО по файлу)').font = Font(bold=True)
    ws_sum.cell(row=check_row + 1, column=2, value=f'=B{check_row}-K{raw_row_idx}').number_format = '#,##0.00" ₽"'
    brand_row = check_row + 3
    brand_cell = ws_sum.cell(
        row=brand_row,
        column=1,
        value='Шаблон и бесплатные инструменты для селлеров WB/Ozon — Unitka (rasputaem.ru/tools/)',
    )
    brand_cell.hyperlink = 'https://rasputaem.ru/tools/?utm_source=xlsx_template&utm_medium=tool&utm_campaign=wb_reconciliation'
    brand_cell.font = Font(size=10, italic=True, color='5038A6', underline='single')
    ws_sum.column_dimensions['A'].width = 52
    ws_sum.freeze_panes = 'A2'

    ws_help = wb.create_sheet('Инструкция')
    instructions = [
        ['Шаблон сверки еженедельного отчёта Wildberries (Unitka / rasputaem.ru)', ''],
        ['', ''],
        ['Шаг 1', 'Откройте еженедельную детализацию Wildberries в XLSX и скопируйте строки операций на лист «Детализация_WB» с сохранением столбцов A–N.'],
        ['Шаг 2', 'На листе «Сводка_по_SKU» перечислите уникальные артикулы поставщика в столбце A и протяните формулы B–K вниз.'],
        ['Шаг 3', 'Проверьте строку «Контроль расхождения (Файл − Сводка по SKU, д.б. 0)» и ячейку нераспознанных строк «К перечислению». Если там не 0,00 ₽ — в файле появились строки без артикула или новая формулировка операции.'],
        ['Шаг 4', 'Введите итоговую сумму к оплате из шапки еженедельного отчёта в WB Partners в ячейку «Итого к оплате из сводки ЛК WB» — нижняя строка покажет расхождение с полным итогом по файлу.'],
        ['Важно', 'При наличии строк возвратов убедитесь, что в вашей выгрузке WB сумма к перечислению по возврату указана со знаком плюс (как в шаблоне). При необходимости проверьте удержания за габариты в течение 7 дней.'],
        ['Подробнее', 'Разбор столбцов XLSX/API и Python-скрипт для автоматической склейки недель: https://rasputaem.ru/articles/avtomatizaciya-sverki-otcheta-wildberries-xlsx-api/'],
    ]
    for row in instructions:
        ws_help.append(row)
    ws_help.cell(row=1, column=1).font = Font(bold=True, size=13, color='351737')
    ws_help.column_dimensions['A'].width = 20
    ws_help.column_dimensions['B'].width = 92
    for r in range(3, len(instructions) + 1):
        ws_help.cell(row=r, column=1).font = Font(bold=True)
        ws_help.cell(row=r, column=2).alignment = Alignment(wrap_text=True)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


if __name__ == '__main__':
    tool_dir = Path(__file__).resolve().parent
    repo_root = tool_dir.parent.parent
    build_sample_detail_xlsx(tool_dir / 'examples' / 'sample_wb_detail.xlsx')
    build_public_template_xlsx(repo_root / 'public' / 'files' / 'wb-weekly-reconciliation-template.xlsx')
    print('Generated sample_wb_detail.xlsx and wb-weekly-reconciliation-template.xlsx')
