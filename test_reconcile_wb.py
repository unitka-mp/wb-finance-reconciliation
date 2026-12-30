import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from reconcile_wb import DetailRow, main, read_wb_xlsx, reconcile_rows


class ReconcileWbTests(unittest.TestCase):
    def test_dedup_return_subtraction_and_penalties(self) -> None:
        rows = [
            DetailRow('SKU-1', '101', 'Продажа', 2000.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 'srid-1', '9001', '10', 1),
            # Дубликат rrd_id=10 при склейке пересекающихся выгрузок должен быть отброшен
            DetailRow('SKU-1', '101', 'Продажа', 2000.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 'srid-1', '9001', '10', 1),
            DetailRow('SKU-1', '101', 'Логистика', 0.0, 120.0, 0.0, 0.0, 0.0, 0.0, 'К клиенту', 'srid-1', '9001', '11', 0),
            # Возврат со стыком недель (srid-old нет в продажах этого пакета), отрицательное значение в API тоже должно корректно вычитаться
            DetailRow('SKU-1', '101', 'Возврат', -500.0, 50.0, 0.0, 0.0, 0.0, 0.0, 'Возврат', 'srid-old', '9001', '12', 1),
            DetailRow('SKU-2', '202', 'Штраф', 0.0, 0.0, 350.0, 40.0, 25.0, 15.0, 'Занижение габаритов', 'srid-2', '9001', '13', 0),
        ]
        result = reconcile_rows(rows, unit_costs={'SKU-1': 600.0})
        totals = result['totals']
        self.assertEqual(totals['rows_unique'], 4)
        self.assertEqual(totals['rows_duplicates_removed'], 1)
        self.assertEqual(totals['penalty_rows_count'], 1)
        self.assertEqual(totals['cross_week_srid_count'], 1)

        sku1 = next(item for item in result['sku_summary'] if item['sa_name'] == 'SKU-1')
        # 2000 sales - 500 returns - 170 logistics = 1330.00
        self.assertEqual(sku1['net_payout'], 1330.0)
        # net_units = 1 - 1 = 0 -> COGS = 0
        self.assertEqual(sku1['cogs'], 0.0)

        sku2 = next(item for item in result['sku_summary'] if item['sa_name'] == 'SKU-2')
        self.assertEqual(sku2['net_payout'], -430.0)
        self.assertIn('7 дней', result['penalty_rows'][0]['note'])
        self.assertEqual(result['cross_week_rows'][0]['srid'], 'srid-old')

    def test_end_to_end_api_aliases_and_cost_csv(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_xlsx = tmp_dir / 'api_export.xlsx'
            out_xlsx = tmp_dir / 'summary.xlsx'
            cost_csv = tmp_dir / 'costs.csv'

            wb = Workbook()
            ws = wb.active
            ws.append(['sa_name', 'nm_id', 'supplier_oper_name', 'ppvz_for_pay', 'delivery_rub', 'penalty', 'storage_fee', 'deduction', 'acceptance', 'bonus_type_name', 'srid', 'realizationreport_id', 'rrd_id', 'quantity'])
            ws.append(['MUG-01', 555, 'Продажа', '1 500,00', 0, 0, 0, 0, 0, '', 's1', 777, 1, 2])
            ws.append(['MUG-01', 555, 'Логистика', 0, '110,50', 0, 20, 0, 10, '', 's1', 777, 2, 0])
            wb.save(in_xlsx)

            with cost_csv.open('w', encoding='utf-8', newline='') as f:
                writer = csv.writer(f)
                writer.writerow(['sa_name', 'unit_cost'])
                writer.writerow(['MUG-01', '300'])

            exit_code = main([str(in_xlsx), '--cost', str(cost_csv), '-o', str(out_xlsx)])
            self.assertEqual(exit_code, 0)
            self.assertTrue(out_xlsx.exists())

            out_wb = load_workbook(out_xlsx, data_only=True)
            self.assertEqual(out_wb.sheetnames, ['Сводка_по_SKU', 'Удержания_и_штрафы', 'Стыки_недель_SRID', 'Итоги_сверки'])
            summary = out_wb['Сводка_по_SKU']
            # Row 2 = MUG-01: net_payout = 1500 - 110.50 - 20 - 10 = 1359.50; cogs = 2 * 300 = 600; margin = 759.50
            self.assertEqual(summary.cell(row=2, column=1).value, 'MUG-01')
            self.assertEqual(summary.cell(row=2, column=12).value, 1359.5)
            self.assertEqual(summary.cell(row=2, column=13).value, 600.0)
            self.assertEqual(summary.cell(row=2, column=14).value, 759.5)
            out_wb.close()

    def test_control_balance_no_sku_renamed_deduction_and_unclassified_ppvz(self) -> None:
        rows = [
            DetailRow('SKU-1', '101', 'Продажа', 1000.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 's1', '9002', '20', 1),
            # Строка без артикула с переименованным удержанием только в deduction (penalty=0)
            DetailRow('(без артикула)', '', 'Компенсация услуг логистики v2', 0.0, 0.0, 0.0, 0.0, 120.0, 0.0, '', '', '9002', '21', 0),
            # Нераспознанная строка в «К перечислению»
            DetailRow('SKU-1', '101', 'Корректировка ВВ', 300.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', '', '9002', '22', 0),
        ]
        result = reconcile_rows(rows)
        control = result['control_balance']
        self.assertEqual(control['no_sku_rows_count'], 1)
        self.assertEqual(control['deductions_diff'], 0.0)
        self.assertEqual(control['unclassified_ppvz_rows_count'], 1)
        self.assertEqual(control['unclassified_ppvz_total'], 300.0)
        self.assertFalse(control['all_columns_balanced'])
        self.assertEqual(len(result['penalty_rows']), 1)
        self.assertEqual(result['penalty_rows'][0]['sa_name'], '(без артикула)')
        self.assertIn('прочего удержания', result['penalty_rows'][0]['note'])

    def test_rrd_id_collision_from_excel_rounding_is_preserved(self) -> None:
        rows = [
            DetailRow('SKU-1', '101', 'Продажа', 1000.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 'srid-A', '9003', '12345678901234500', 1),
            # Разные srid и сумма, но одинаковый rrd_id (симуляция округления >15 цифр в Excel)
            DetailRow('SKU-1', '101', 'Продажа', 2500.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 'srid-B', '9003', '12345678901234500', 1),
            # Точный дубликат первой строки должен быть удалён
            DetailRow('SKU-1', '101', 'Продажа', 1000.0, 0.0, 0.0, 0.0, 0.0, 0.0, '', 'srid-A', '9003', '12345678901234500', 1),
        ]
        result = reconcile_rows(rows)
        totals = result['totals']
        self.assertEqual(totals['rows_duplicates_removed'], 1)
        self.assertEqual(totals['rows_unique'], 2)
        self.assertEqual(totals['sales_payout'], 3500.0)
        self.assertEqual(result['control_balance']['rrd_id_collisions_count'], 1)
        self.assertEqual(len(result['rrd_collision_rows']), 1)

    def test_sample_file_if_generated_parses_cleanly(self) -> None:
        sample = Path(__file__).resolve().parent / 'examples' / 'sample_wb_detail.xlsx'
        if not sample.exists():
            self.skipTest('sample_wb_detail.xlsx not generated yet')
        rows = read_wb_xlsx(sample)
        result = reconcile_rows(rows)
        self.assertEqual(result['totals']['rows_duplicates_removed'], 1)
        self.assertEqual(result['totals']['sku_count'], 3)


if __name__ == '__main__':
    unittest.main()
