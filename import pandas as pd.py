import pandas as pd
import os
import re
from openpyxl import load_workbook

class ExcelFileStorage:
    def __init__(self):
        self.excel_data = None
        self.file_path = None
        self.template_path = None
        self.template_wb = None
    
    def accept_excel_file(self, file_path):
        if not os.path.exists(file_path):
            print(f"Файл {file_path} не найден!")
            return False
        try:
            self.excel_data = pd.read_excel(file_path)
            self.file_path = file_path
            global a
            a = self.excel_data
            print(f"Excel файл загружен: {file_path}, размер {len(self.excel_data)}×{len(self.excel_data.columns)}")
            return True
        except Exception as e:
            print(f"Ошибка загрузки файла: {e}")
            return False

    def load_template(self, template_path):
        if not os.path.exists(template_path):
            print(f"Шаблон {template_path} не найден!")
            return False
        try:
            self.template_path = template_path
            self.template_wb = load_workbook(template_path)
            print(f"Шаблон загружен: {template_path}")
            return True
        except Exception as e:
            print(f"Ошибка загрузки шаблона: {e}")
            return False

    def write_text_to_template_by_word(self, text_to_write, word_pattern, sheet_name=None, cell=None):
        if self.template_wb is None or not word_pattern:
            return False
        try:
            sheet = self.template_wb.active if sheet_name is None else self.template_wb.get(sheet_name)
            if sheet is None:
                print(f"Лист {sheet_name} не найден")
                return False
            cells = [sheet[cell]] if cell else [c for row in sheet.iter_rows() for c in row]
            pattern = re.compile(word_pattern, re.IGNORECASE)
            replaced = False
            for cell_obj in cells:
                if cell_obj.value and isinstance(cell_obj.value, str):
                    new_value, count = pattern.subn(text_to_write, cell_obj.value)
                    if count > 0:
                        cell_obj.value = new_value
                        replaced = True
            if replaced:
                save_path = os.path.splitext(self.template_path)[0] + "_с_вставленными_данными.xlsx"
                self.template_wb.save(save_path)
                print(f"Файл сохранён: {save_path}")
                return True
            else:
                print("Совпадения для замены не найдены")
                return False
        except Exception as e:
            print(f"Ошибка замены текста: {e}")
            return False

    def find_car_numbers(self):
        if self.excel_data is None:
            print("Данные не загружены!")
            return []
        pattern = r'[АВЕКМНОРСТУХABEKMHOPCTYX]\d{3}[АВЕКМНОРСТУХABEKMHOPCTYX]{2}\d{3}'
        found_numbers = []
        for column in self.excel_data.columns:
            for i, val in enumerate(self.excel_data[column]):
                if pd.notna(val):
                    matches = re.findall(pattern, str(val).upper().replace(" ", ""), re.IGNORECASE)
                    if matches:
                        found_numbers.append((matches[0], i))
                        if len(found_numbers) >= 10:
                            return found_numbers
        if not found_numbers:
            print("Номера машин не найдены")
        return found_numbers

    def find_car_model_by_row_index(self, row_index):
        if self.excel_data is None or not (0 <= row_index < len(self.excel_data)):
            return None
        row = self.excel_data.iloc[row_index]
        for col in ['Модель', 'Model', 'Марка', 'Марка автомобиля', 'Модель машины']:
            if col in self.excel_data.columns and pd.notna(row[col]):
                return str(row[col])
        return None

    def find_car_by_number(self, car_number_pattern):
        if self.excel_data is None:
            return None
        for column in self.excel_data.columns:
            for i, val in enumerate(self.excel_data[column]):
                if pd.notna(val) and re.search(car_number_pattern, str(val), re.IGNORECASE):
                    return self.excel_data.iloc[i]
        return None

def main():
    global a
    file_path = r"C:\Users\DIGMA\Desktop\Копия 1 кв 2025г .xlsx"
    template_path = r"C:\Users\DIGMA\Desktop\Копия ЗН шаблон 1.xlsx"
    if not excel_storage.accept_excel_file(file_path) or not excel_storage.load_template(template_path):
        return
    found_numbers = excel_storage.find_car_numbers()
    if found_numbers:
        first_num, idx = found_numbers[0]
        excel_storage.write_text_to_template_by_word(first_num, r'НАШНОМЕР')
        car_model = excel_storage.find_car_model_by_row_index(idx)
        if car_model:
            excel_storage.write_text_to_template_by_word(car_model, r'НАШАМОДЕЛЬ')
        result = excel_storage.find_car_by_number(first_num)
        if result is not None:
            print(f"ТС: {result.get('ТС', '')}")
            print(f"Модель: {result.get('Модель', '')}")
    car_number = input("Введите номер для поиска (Enter для пропуска): ").strip()
    if car_number:
        result = excel_storage.find_car_by_number(car_number)
        if result is not None:
            print(f"ТС: {result.get('ТС', '')}")
            print(f"Модель: {result.get('Модель', '')}")
        else:
            print("Данные не найдены")
    print(f"Переменная 'a': {type(a)} {len(a)} строк {len(a.columns)} столбцов")

if __name__ == "__main__":
    excel_storage = ExcelFileStorage()
    a = None
    main()
