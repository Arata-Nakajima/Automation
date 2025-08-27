import os
import re
import sys
import time
import openpyxl
import win32com.client
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from pywinauto import Application
from pywinauto import Desktop

num_index = 0

# ファイル名とセルの指定
source_sheet = "申請書"

target_folder = r"C:\Users\nakaj\Downloads\card_key_script_test"
target_file = "新システムDB.xlsm"  # プルダウン変更対象のファイル
#target_file = os.path.join(target_folder, target_file_name)

# プルダウンを許可にする処理
def set_dropdown(cell, target_ws):
    # 既存のデータ検証を削除（必要に応じて）
    dv_to_remove = []
    for dv in target_ws.data_validations.dataValidation:
        # 対象セルにかかっている検証ルールを削除
        if cell in dv.cells:
            dv_to_remove.append(dv)
    for dv in dv_to_remove:
        target_ws.data_validations.dataValidation.remove(dv)

    # 許可リストを作成（例: "許可", "禁止"）
    dv = DataValidation(type="list", formula1='"許可,禁止"', allow_blank=True)
    target_ws.add_data_validation(dv)
    dv.add(cell)

def get_permission_room_list(source_file, row, start_col='E', end_col='AL'):
    source_wb = openpyxl.load_workbook(source_file, keep_vba = True)
    source_ws = source_wb[source_sheet]

    start_col_index = column_index_from_string(start_col)
    end_col_index = column_index_from_string(end_col)

    permission_list = []

    for col_idx in range(start_col_index, end_col_index + 1):
        col_letter = get_column_letter(col_idx)
        cell_value = source_ws[f"{col_letter}{row}"].value
        #print("Column, Value", col_letter, cell_value, row)
        #if cell_value == "〇":
        if cell_value != None:
            permission_list.append(col_letter)
            #print("Column, Value", col_letter, cell_value, row)

    return permission_list

def set_permissions(permission_list, target_ws):

    dp_cell = target_ws.Range("C6, C9, C12, C15").Value = ""
    dp_cell = target_ws.Range("D6, D9, D12, D15, D18").Value = ""
    dp_cell = target_ws.Range("E6, E9, E12, E15, E18").Value = ""
    dp_cell = target_ws.Range("F9, F12, F15").Value = ""
    dp_cell = target_ws.Range("G6, G9, G12").Value = ""
    dp_cell = target_ws.Range("H6, H9, H12, H15").Value = ""
    dp_cell = target_ws.Range("I6, I9, I12, I15").Value = ""
    dp_cell = target_ws.Range("J6, J9, J12, J15").Value = ""
    dp_cell = target_ws.Range("K6, K9, K12, K15").Value = ""
    dp_cell = target_ws.Range("L9, L12").Value = ""
    dp_cell = target_ws.Range("F6, G15, J15, C18, F18").Value = "許可"
    
    for col in permission_list:
      if col ==   "E" : dp_cell = target_ws.Range("D15").Value = "許可"
      elif col == "F" : dp_cell = target_ws.Range("E15").Value = "許可"
      elif col == "G" : dp_cell = target_ws.Range("F15").Value = "許可"
      elif col == "H" : dp_cell = target_ws.Range("H15").Value = "許可"
      elif col == "I" : dp_cell = target_ws.Range("I15").Value = "許可"
      elif col == "J" : dp_cell = target_ws.Range("K15").Value = "許可"
      elif col == "K" : dp_cell = target_ws.Range("C12").Value = "許可"
      elif col == "L" : dp_cell = target_ws.Range("D12").Value = "許可"
      elif col == "M" : dp_cell = target_ws.Range("E12").Value = "許可"
      elif col == "N" : dp_cell = target_ws.Range("F12").Value = "許可"
      elif col == "O" : dp_cell = target_ws.Range("G12").Value = "許可"
      elif col == "P" : dp_cell = target_ws.Range("H12").Value = "許可"
      elif col == "Q" : dp_cell = target_ws.Range("I12").Value = "許可"
      elif col == "R" : dp_cell = target_ws.Range("J12").Value = "許可"
      elif col == "S" : dp_cell = target_ws.Range("K12").Value = "許可"
      elif col == "T" : dp_cell = target_ws.Range("L12").Value = "許可"
      elif col == "U" : dp_cell = target_ws.Range("C9 ").Value = "許可"
      elif col == "V" : dp_cell = target_ws.Range("D9 ").Value = "許可"
      elif col == "W" : dp_cell = target_ws.Range("E9 ").Value = "許可"
      elif col == "X" : dp_cell = target_ws.Range("F9 ").Value = "許可"
      elif col == "Y" : dp_cell = target_ws.Range("G9 ").Value = "許可"
      elif col == "Z" : dp_cell = target_ws.Range("H9 ").Value = "許可"
      elif col == "AA": dp_cell = target_ws.Range("I9 ").Value = "許可"
      elif col == "AB": dp_cell = target_ws.Range("J9 ").Value = "許可"
      elif col == "AC": dp_cell = target_ws.Range("K9 ").Value = "許可"
      elif col == "AD": dp_cell = target_ws.Range("L9 ").Value = "許可"
      elif col == "AE": dp_cell = target_ws.Range("D6 ").Value = "許可"
      elif col == "AF": dp_cell = target_ws.Range("C6 ").Value = "許可"
      elif col == "AG": dp_cell = target_ws.Range("G6 ").Value = "許可"
      elif col == "AH": dp_cell = target_ws.Range("G6 ").Value = "許可"
      elif col == "AI": dp_cell = target_ws.Range("H6 ").Value = "許可"
      elif col == "AJ": dp_cell = target_ws.Range("I6 ").Value = "許可"
      elif col == "AK": dp_cell = target_ws.Range("J6 ").Value = "許可"
      elif col == "AL": dp_cell = target_ws.Range("K6 ").Value = "許可"

      #set_dropdown(target_ws, "C15", ["許可"])

def get_card_nums_from_text(file_path):
    numbers = []
    number_pattern = re.compile(r'\d+\.\d+|\d+')  # 小数または整数のパターン

    with open(file_path, 'r', encoding='utf-8') as file:
        for line in file:
            found_numbers = number_pattern.findall(line)
            # 各行で見つかった数値をfloatまたはintに変換してリストに追加
            for num_str in found_numbers:
                if '.' in num_str:
                    numbers.append(float(num_str))
                else:
                    numbers.append(int(num_str))
    return numbers

def push_reflect_buttom():
    #excel = win32com.client.Dispatch("Excel.Application")
    #excel.Visible = False  # 処理中のExcelを非表示に

    try:
        #target_file_path = os.path.join(target_folder, target_file)
        #target_wb = excel.Workbooks.Open(target_file_path)

        excel.Application.Run("新システムDB.xlsm!反映.反映")

        #app = Application().connect(title_re="DBNに反省しました")  # 対象ウィンドウを指定
        #app = Application().connect(title_re=".*Excel.*")  # 対象ウィンドウを指定
        #dlg = app.top_window()
        #app = Application(backend="uia").connect(title_re=".*Excel.*")
        #dlg = app.window(title_re=".*反映*")

        #app = Application(backend="win32")
        #app = Application(backend="uia")
        #dlg = app.connect(title_re=".*DBN.*").window(title_re=".*DBN.*")
        #dlg.OK.click()
        #dlg['OK'].click()

        #time.sleep(3)

        #app = Desktop(backend="uia")
        #for w in app.windows():
        #  print(w.window_text())

        target_wb.Save()
        target_wb.Close()
        #print("after reflect", target_ws['B2'].value)
        #time.sleep(1)
        #print(f"マクロ '{macro_name}' を実行しました。")    except Exception as e:
    except Exception as e:
        print(f"VBA実行エラー: {e}")

    finally:
        print("Reflected to the DB")
        excel.Quit()

def process_single_application_form(source_file, card_nums, i, start_row=10, column='B'):

  excel = win32com.client.Dispatch("Excel.Application")
  excel.Visible = True
  #disp_wb = excel.Workbooks.Open("新システムDB.xlsm")
  #disp_sheet = disp_wb.Sheets("floor")
  #disp_sheet.Activate()

  #print("source file", source_file)
  # 判定元のExcelファイルを読み込み
  source_wb = openpyxl.load_workbook(source_file, keep_vba = True)
  source_ws = source_wb[source_sheet]

  # 対象ファイルを読み込み
  #target_wb = openpyxl.load_workbook(target_file, keep_vba = True)
  #target_ws = target_wb["floor"]
  target_wb = excel.Workbooks.Open("新システムDB.xlsm")
  target_ws = target_wb.Sheets("floor")
  target_ws.Activate()

  global num_index 
  row = start_row

  while True:
    #print("row", row)
    cell_value = source_ws[f"{column}{row}"].value

    if cell_value is None:
      break

    if i == 0 : #NEW_ISSUE
      target_ws.Range('A2').Value = card_nums[num_index] # Set card number
      target_ws.Range('G2').Value = card_nums[num_index] # Set card number
      #print(card_nums[num_index], target_ws.Range('B2').Value, target_ws.Range('D2').Value)
      #target_ws['A2'].value = card_nums[num_index] # Set card number
      #target_ws['G2'].value = card_nums[num_index] # Set card number
      #print(card_nums[num_index], target_ws['B2'].value, target_ws['D2'].value)
      num_index += 1

      #print(card_nums[num_index], target_ws['B2'].value, target_ws['D2'].value)
      #target_ws['B2'].value = cell_value # Set name
      #target_ws['D2'].value = source_ws['D4'].value # Set organization
      target_ws.Range('B2').Value = cell_value # Set name
      target_ws.Range('D2').Value = source_ws['D4'].value # Set organization
      #print(card_nums[num_index], cell_value, source_ws['D4'].value)
      #print(card_nums[num_index], target_ws['B2'].value, target_ws['D2'].value)
  
    else : #CHAGE_PERMISSION
      column = 'A'
      target_ws.Range('A2').Value = source_ws[f"{column}{row}"].value # Set card number
      #print( source_ws[f"{column}{row}"].value, column, row, source_ws["A11"].value, source_file )

    print(int(target_ws.Range('A2').Value), target_ws.Range('B2').Value, target_ws.Range('D2'))
    permission_list = get_permission_room_list(source_file, row)
    #print("permissions", permission_list, row)
    set_permissions(permission_list, target_ws)

    #print("before save", i, target_ws['B2'].value, target_file)
    #target_wb.save(target_file)
    #target_wb.close()
    input().rstrip("\r\n")
    target_wb.RefreshAll()
    #excel.CalculateUntilAsyncQueriesDone()
    #time.sleep(2)
    target_wb.Save()
    #push_reflect_buttom()
    excel.Application.Run("新システムDB.xlsm!反映.反映")
    #print(int(target_ws.Range('A2').Value), target_ws.Range('B2').Value, target_ws.Range('D2'))

    row += 1


def main():

  os.chdir(os.path.dirname(os.path.abspath(sys.argv[0])))

  for i in range(2) :
    card_nums = [] 

    skip = 0
    if i == 0 : # NEW_ISSUE
      source_folder = r"C:\Users\nakaj\Downloads\card_key_script_test\new_issue"
      card_nums = get_card_nums_from_text("card_num.txt")
      if not os.listdir(source_folder) : skip = 1
    else : # CHANGE_PERMISSION
      source_folder = r"C:\Users\nakaj\Downloads\card_key_script_test\change_permission"
      if not os.listdir(source_folder) : skip = 1

    if skip == 0 :
      files = [f for f in os.listdir(source_folder) if os.path.isfile(os.path.join(source_folder, f))]
  
      for file_name in files:
        source_file = os.path.join(source_folder, file_name)
        process_single_application_form(source_file, card_nums, i)

#if __name__ == "__main__":
#    main()

try:
    # 本来の処理
    main()

except Exception as e:
    import traceback
    traceback.print_exc()
    input("エラー内容を確認後、Enterで閉じます")
finally:
    input("処理が完了しました。Enterキーを押すと閉じます。")
