"""Домашнее задание.

Написать скрипт, генерирующий отчет о структуре файлов и папок на жестком диске.

Путь к анализируемой папке должен задаваться в параметре командной строки --path
Путь к отчету должен задаваться через параметр командной строки --report
Тип отчета (docx, xlsx, pdf, csv, json) должен определяться из расширения файла отчета. Если указано другое расширение, выдать сообщение об ошибке
Формат вывода в каждый вид отчета - на ваше усмотрение. Выводится имя, размер (для файлов, для папок - слово ПАПКА или FOLDER), дата изменения
Анализируется текущая папка и вложенные папки. Если встречаются ZIP-архивы, они рассматриваются как вложенные папки. Символические ссылки не анализируются
Не забываем про README.MD и requirements.txt
"""

import argparse
import csv
import datetime
import json
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from fpdf import FPDF
from openpyxl import Workbook


class CollectForm:
    """Класс сбора и формирования отчетов."""
    def __init__(self, root_path:str, form_path:str):
        """Constructor."""
        self.__root_path = root_path
        self.__form_path = form_path
        self.__root = self.read_data(Path(root_path))

    def print_data(self):
       """Print."""
       print(self.__root)

    def conv_to_list(self, row_id:str, dict_data:dict, list_data:list)->list:
       """Conv to list."""       
       for key, value in dict_data.items():
          if type(value) is dict:
             list_data.append([ row_id, 'FOLDER','' ,''])
             self.conv_to_list(f'{row_id}/{key}', value, list_data)
          else:  
             arr = value.split(', ')          
             list_data.append([ row_id, arr[0], arr[1], arr[2]])

       return list_data

    def save_json(self):
       """JSON."""
       with Path.open(f'{self.__form_path}/data.json', 'w', encoding='utf-8') as f:
        json.dump(self.__root, f, ensure_ascii=False, indent=4)

    def save_csv(self):
       """CSV."""
       with Path.open(f'{self.__form_path}/data.csv', 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)        
        writer.writerows(self.conv_to_list(self.__root_path, self.__root,[['Folder', 'File', 'Size', 'Time']])) 

    def save_pdf(self):
       """PDF."""
       #не использую PyPDF2, т.к. нет отрисовки таблиц, нашел fpdf2 (не fpdf) 

       pdf = FPDF()
       pdf.add_page()
       pdf.set_auto_page_break(auto=True, margin=15)
       #pdf.set_font('Arial', size=12)
       #pdf.add_font('DejaVu', '', '/home/spade/Projects/dz06/src/dz06/DejaVuSans.ttf', uni=True)
       pdf.add_font('DejaVu', '', 'DejaVuSans.ttf', uni=True)  
       pdf.set_font('DejaVu', size=6)
       
       col_width = pdf.w / 4 - 10  

       for val in self.conv_to_list(self.__root_path, self.__root,[['Folder', 'File', 'Size', 'Time']]): #для кириллицы
        pdf.cell(col_width, 10, txt=str(val[0]), border=1)
        pdf.cell(col_width, 10, txt=str(val[1]), border=1)
        pdf.cell(col_width, 10, txt=str(val[2]), border=1)
        pdf.cell(col_width, 10, txt=str(val[3]), border=1)
        pdf.ln()
        
       with Path.open(f'{self.__form_path}/data.pdf', 'wb') as f:
          f.write(pdf.output())

    def save_xlsx(self):
       """XLSX."""
       wb = Workbook()
       ws = wb.active
       ws.title = 'Пример'

       for val in self.conv_to_list(self.__root_path, self.__root,[['Folder', 'File', 'Size', 'Time']]):
          ws.append(val)

       wb.save(f'{self.__form_path}/data.xlsx')

    def save_docx(self):
       """DOCX."""
       doc = Document()
       doc.add_heading('Документ', 0)
       doc.add_paragraph('Это абзац текста в Word.')
       
       table = doc.add_table(rows=1, cols=4)       
       table.style = 'Table Grid' 
       table.cell(0, 0).text = 'Folder'
       table.cell(0, 1).text = 'File'
       table.cell(0, 2).text = 'Size'
       table.cell(0, 3).text = 'Time'

       for val in self.conv_to_list(self.__root_path, self.__root,[]):
          new_row = table.add_row()
          new_row.cells[0].text = val[0]
          new_row.cells[1].text = val[1]
          new_row.cells[2].text = val[2]
          new_row.cells[3].text = val[3]


       doc.save(f'{self.__form_path}/data.docx')

    def read_data(self, root_path)->dict:
        """Функция чтение иерархии папок."""     
        try:
            data_dict = {}

            for f in root_path.iterdir():
               if f.is_dir():
                    folder_path = root_path / f.name
             
                    data_dict[f.name] = self.read_data(folder_path)
               else:  
                  if f.suffix == '.zip':
                     data_dict[f.name] = {}
                     with ZipFile(f, 'r') as zipf:
                        for info in zipf.infolist():
                           data_dict[f.name][info.filename] = f'{info.filename}, {info.file_size} байт, {datetime.datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")}'
                  else:
                     data_dict[f.name] = f'{f.name}, {f.stat().st_size} байт, {datetime.datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")}'

            return data_dict  
        except Exception as e:
            print(e)

parser = argparse.ArgumentParser(description='Отчет о структуре файлов')

parser.add_argument('--path', type=str, help='Путь к анализируемой папке')
parser.add_argument('--report', type=str, help='Путь к отчетам')
parser.add_argument('--ext', type=str, help='Тип отчета (docx, xlsx, pdf, csv, json) или all')

arg_val = parser.parse_args()  

if True:
   Form = CollectForm(arg_val.path, arg_val.report)

   match arg_val.ext.lower():
      case 'docx':
         Form.save_docx()
      case 'xlsx':
         Form.save_xlsx()
      case 'pdf':
         Form.save_pdf()
      case 'csv':
         Form.save_csv()
      case 'json':
         Form.save_json()
      case 'all':
         Form.save_csv()
         Form.save_json()
         Form.save_xlsx()
         Form.save_docx()
         Form.save_pdf()
      case _:
         print(f'--ext={arg_val.ext}, а должен быть из списка docx, xlsx, pdf, csv, json или all')
else:
   p = '/home/spade/Projects/test'
   Form = CollectForm(p, p)
   Form.save_csv()
   Form.save_json()
   Form.save_xlsx()
   Form.save_docx()
   Form.save_pdf()
   #Form.print_data()