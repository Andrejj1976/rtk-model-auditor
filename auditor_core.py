import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill


class RtkModelAuditor:
    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.p5_rtk_ins = 0.30          # РТК: Ставка страховых взносов
        self.p6_rtk_inj = 0.002         # РТК: Травматизм
        self.p7_rtk_nr = 0.101          # РТК: К накладных расходов (собств. работы)
        self.p11_gm1_dzo = 0.135        # РТК: GM1 по кубикам ДЗО СС 5%
        self.p16_dzo_ins = 0.15         # ДЗО: Ставка страховых взносов
        self.p17_dzo_inj = 0.002        # ДЗО: Травматизм
        self.p18_dzo_nr = 0.2247        # ДЗО: К накладных расходов (ФОТ ПП)
        self.p20_nds = 0.22             # НДС (22%)
        self.l1_own_share = 0.05        # Доля исполнения ПАО СС (5%)

    def run_all_calculations(self, j5_revenue: float, k18_dzo_fot: float) -> dict:
        j9_dzo_frame = j5_revenue * (1 - self.p11_gm1_dzo)
        k6_pao_work = -j5_revenue * self.l1_own_share * (1 - self.p11_gm1_dzo)
        k7_dzo_rev_total = j9_dzo_frame + k6_pao_work
        j12_not_transferred = k6_pao_work

        j10_rtk_gm = j5_revenue - j9_dzo_frame
        j15_rtk_cm = j10_rtk_gm - j12_not_transferred

        j18_rtk_fot = j5_revenue * 0.5 * self.l1_own_share / (1 + self.p5_rtk_ins + self.p6_rtk_inj)
        j19_rtk_tax = j18_rtk_fot * (self.p5_rtk_ins + self.p6_rtk_inj)
        j21_rtk_nr_ss = j5_revenue * 0.5 * self.l1_own_share
        j22_rtk_nr_sub = (j9_dzo_frame + j12_not_transferred) * self.p7_rtk_nr - j21_rtk_nr_ss + (j18_rtk_fot + j19_rtk_tax) * self.p7_rtk_nr
        j17_rtk_prod = j18_rtk_fot + j19_rtk_tax + j21_rtk_nr_ss + j22_rtk_nr_sub

        k19_dzo_tax = k18_dzo_fot * (self.p16_dzo_ins + self.p17_dzo_inj)
        k22_dzo_nr = k18_dzo_fot * self.p18_dzo_nr
        k17_dzo_prod = k18_dzo_fot + k19_dzo_tax + k22_dzo_nr

        j23_rtk_oibda = j15_rtk_cm - j17_rtk_prod
        k23_dzo_oibda = k7_dzo_rev_total - k17_dzo_prod
        l23_gk_oibda = j23_rtk_oibda + k23_dzo_oibda

        pk_b21_rev = j5_revenue
        pk_b25_rtl_frame = pk_b21_rev * (1 - 0.1157)
        pk_c21_rtl_rev = pk_b25_rtl_frame
        pk_c22_pao_work = -pk_b21_rev * 0.05 * (1 - 0.1157)
        pk_c23_rtl_total = pk_c21_rtl_rev + pk_c22_pao_work

        pk_c42_rtl_fot = k18_dzo_fot
        pk_c43_rtl_tax = pk_c42_rtl_fot * (self.p16_dzo_ins + self.p17_dzo_inj)
        pk_c46_rtl_nr = pk_c42_rtl_fot * self.p18_dzo_nr
        pk_c41_rtl_prod = pk_c42_rtl_fot + pk_c43_rtl_tax + pk_c46_rtl_nr
        pk_c47_rtl_oibda = pk_c23_rtl_total - pk_c41_rtl_prod

        sub_e4 = k7_dzo_rev_total
        sub_d4 = sub_e4 * (1 + self.p20_nds)

        return {
            "Калькулятор": {
                "Выручка РТК без НДС (J5)": j5_revenue,
                "Объем расходной рамки ДЗО (J9)": j9_dzo_frame,
                "Выручка ДЗО ИТОГО (K7)": k7_dzo_rev_total,
                "ФОТ РТК (J18)": j18_rtk_fot,
                "Налоги РТК (J19)": j19_rtk_tax,
                "НР прямые на СС ПАО (J21)": j21_rtk_nr_ss,
                "НР от подряда РТК (J22)": j22_rtk_nr_sub,
                "ФОТ ДЗО (K18)": k18_dzo_fot,
                "Налоги ДЗО (K19)": k19_dzo_tax,
                "НР ДЗО (K22)": k22_dzo_nr,
                "OIBDA РТК (J23)": j23_rtk_oibda,
                "OIBDA ДЗО (K23)": k23_dzo_oibda,
                "OIBDA ГК МСФО (L23)": l23_gk_oibda,
            },
            "ПК": {
                "Выручка ДД/РД РТК (B21)": pk_b21_rev,
                "Рамка РТ Лабс (B25)": pk_b25_rtl_frame,
                "Выручка РТ Лабс ИТОГО (C23)": pk_c23_rtl_total,
                "Затраты на персонал РТ Лабс (C42)": pk_c42_rtl_fot,
                "Налоги РТ Лабс (C43)": pk_c43_rtl_tax,
                "Накладные расходы РТ Лабс (C46)": pk_c46_rtl_nr,
                "OIBDA РТ Лабс (C47)": pk_c47_rtl_oibda,
            },
            "Субподряд": {
                "Сумма без НДС (E4)": sub_e4,
                "Сумма с НДС (D4)": sub_d4,
            }
        }

    def audit_excel_errors(self) -> list:
        if not self.excel_path or not os.path.exists(self.excel_path):
            return list((
                ("Файл не выбран", "-", "-", "Исходный Excel-файл не указан, выполнен только расчет."),
            ))

        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        errors_found = list()

        excel_error_tags = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A")
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if isinstance(cell.value, str):
                        for tag in excel_error_tags:
                            if tag in cell.value:
                                errors_found.append((
                                    "Битая формула", sheet_name, cell.coordinate,
                                    f"Обнаружена ошибка {tag} в формуле: {cell.value}"
                                ))

        if "Калькулятор" in wb.sheetnames and "ПК" in wb.sheetnames:
            gm_calc = wb["Калькулятор"]["P11"].value
            gm_pk = wb["ПК"]["D10"].value
            if isinstance(gm_calc, (int, float)) and isinstance(gm_pk, (int, float)):
                if abs(gm_calc - gm_pk) > 0.0001:
                    errors_found.append((
                        "Расхождение маржи", "Калькулятор / ПК", "P11 vs D10",
                        f"Разная маржа ДЗО: Калькулятор = {gm_calc*100:.2f}%, ПК = {gm_pk*100:.2f}%"
                    ))

            h1_val = wb["Калькулятор"]["H1"].value
            f1_text = str(wb["Калькулятор"]["F1"].value or "")
            if "10%" in f1_text and h1_val == 0.01:
                errors_found.append((
                    "Ошибка коэффициента", "Калькулятор", "H1",
                    "В заголовке F1 указано СС 10%, но в ячейке H1 задано 0.01 (1%)"
                ))

        if "ПК" in wb.sheetnames:
            ws_pk = wb["ПК"]
            b14_f = str(ws_pk["B14"].value or "")
            g14_f = str(ws_pk["G14"].value or "")
            if "1.22" in b14_f and "1.2" in g14_f and "1.22" not in g14_f:
                errors_found.append((
                    "Разные ставки НДС", "ПК", "B14 vs G14",
                    f"В столбце B НДС 22% ({b14_f}), а в столбце G — НДС 20% ({g14_f})"
                ))

            for coord in ("B42", "B43", "B45", "C42"):
                val = ws_pk[coord].value
                if isinstance(val, (int, float)) and val != 0:
                    errors_found.append((
                        "Ручное число (не формула)", "ПК", coord,
                        f"Вбито фиксированное число {val} вместо формулы"
                    ))

        return errors_found

    def save_report_to_excel(self, results: dict, audit_errors: list, output_filename: str):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        error_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")

        for sheet_name, metrics in results.items():
            ws = wb.create_sheet(title=sheet_name)
            ws.append(("Показатель", "Значение (руб.)"))
            for cell in next(ws.iter_rows(min_row=1, max_row=1)):
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")

            for name, val in metrics.items():
                ws.append((name, round(val, 2)))

            for cell in ws["B"]:
                if cell.row > 1:
                    cell.number_format = '#,##0.00'

            ws.column_dimensions["A"].width = 42
            ws.column_dimensions["B"].width = 20

        ws_audit = wb.create_sheet(title="Аудит ошибок")
        ws_audit.append(("Тип ошибки", "Лист", "Ячейка", "Подробное описание проблемы"))
        for cell in next(ws_audit.iter_rows(min_row=1, max_row=1)):
            cell.font = header_font
            cell.fill = error_fill
            cell.alignment = Alignment(horizontal="center")

        if audit_errors:
            for err_row in audit_errors:
                ws_audit.append(err_row)
        else:
            ws_audit.append(("Ошибок не найдено", "-", "-", "Все формулы и ставки корректны"))

        ws_audit.column_dimensions["A"].width = 26
        ws_audit.column_dimensions["B"].width = 20
        ws_audit.column_dimensions["C"].width = 14
        ws_audit.column_dimensions["D"].width = 75

        wb.save(output_filename)