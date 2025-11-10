import os
import tkinter
import tkinter.filedialog
import tkinter.messagebox
import xlwings as xw
from sys import exit
import sys
import traceback
import configparser

# 値を数字に変換できるか確認用メソッド
def try_parse(s):
    try:
        # float() への変換を試みる (最も汎用的な数値チェック)
        result = float(s)
        return True, result
    except ValueError:
        # 変換できなかった場合は失敗を返す
        return False, None

# ファイル選択ダイアログの表示
root = tkinter.Tk()
root.withdraw()
fTyp = [("","xls"),("","xlsx")]
fTyp_conf = [("","ini")]
iDir = os.path.abspath(os.getcwd())

# 列数表示用リスト
clumn_list = ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S',\
              'T','U','V','W','X','Y','Z','AA','AB','AC','AD','AE','AF','AG','AH','AI','AJ','AK',\
              'AL','AM','AN','AO','AP','AQ','AR','AS','AT','AU','AV','AW','AX','AY','AZ']

try:

    # 設定ファイルのパスの取得
    tkinter.messagebox.showinfo('Excelデータコピープログラム','設定ファイルを選択してください')
    ini_path = tkinter.filedialog.askopenfilename(filetypes = fTyp_conf,initialdir = iDir)

    # 必要な値が指定されていなかったら処理終了
    if len(ini_path) == 0:
        tkinter.messagebox.showinfo('Excelデータコピープログラム','設定ファイルが指定されていません。\n処理を終了します。')
        exit()

    # 設定ファイル読み込み
    config = configparser.ConfigParser()
    config.read(ini_path, encoding='utf-8')

    # 設定値を取得
    src_diff_col = config['SRC']['Src_Diff_Col']
    get_col = config['SRC']['Get_Col']
    dst_diff_col = config['DST']['Dst_Diff_Col']
    set_col = config['DST']['Set_Col']
    cal_val = config['PROC']['Cal_Val']
    add_val = config['PROC']['Add_Val']

    # 列名が正しく入力されているか確認
    clumn_list.index(src_diff_col)
    clumn_list.index(get_col)
    clumn_list.index(dst_diff_col)
    clumn_list.index(set_col)

except ValueError:
    tkinter.messagebox.showinfo('Excelデータコピープログラム','列番号の取得に失敗しました。\nA～AZまでの値を入力してください。')
    exit()

msg = ('以下の設定でExcelコピーを実行します。\nよろしいですか？' \
       '\n\n値を取得したいファイルの比較する列：' + src_diff_col +
       '\n値を取得したいファイルの取得する列：' + get_col +
       '\n値を書き込みたいファイルの比較する列：' + dst_diff_col +
       '\n値を書き込みたいファイルの書き込みをする列：' + set_col +
       '\n取得した値を四則演算する場合の計算設定：' + cal_val +
       '\n取得した値に追記する文字列：' + add_val +
       '\n\n ※データの書き込みは指定した列を上書きするので注意してください。'
)
result = tkinter.messagebox.askyesno('Excelデータコピープログラム',msg)

if result == False:
    exit()

# コピー元ファイルのパスの取得
tkinter.messagebox.showinfo('Excelデータコピープログラム','データを取得したいExcelファイルを選択してください')
src_path = tkinter.filedialog.askopenfilename(filetypes = fTyp,initialdir = iDir)

# 必要な値が指定されていなかったら処理終了
if len(src_path) == 0:
    tkinter.messagebox.showinfo('Excelデータコピープログラム','コピー元ファイルが指定されていません。\n処理を終了します。')
    exit()


# コピー先ファイルパスの取得
tkinter.messagebox.showinfo('Excelデータコピープログラム','データを書き込みたいExcelファイルを選択してください')
dst_path = tkinter.filedialog.askopenfilename(filetypes = fTyp,initialdir = iDir)

# 必要な値が指定されていなかったら処理終了
if len(dst_path) == 0:
    tkinter.messagebox.showinfo('Excelデータコピープログラム','コピー先ファイルが指定されていません。\n処理を終了します。')
    exit()

tkinter.messagebox.showinfo('Excelデータコピープログラム',"データのコピーを開始します。")

try:

    # excelアプリの非表示を設定
    app = xw.App(visible=False,add_book=False)

    # コピー元ファイルを読み込み
    src_wb = app.books.open(src_path)
    src_sht = src_wb.sheets.active
    # データが入力されている最終行を取得
    last_row = src_sht.range(src_diff_col + str(src_sht.cells.last_cell.row)).end('up').row
    src_diff_list = src_sht.range(src_diff_col+'1:'+src_diff_col+str(last_row)).value
    get_list = src_sht.range(get_col+'1').resize(len(src_diff_list), 1).value

    # コピー先ファイルの読み込み
    dst_wb = app.books.open(dst_path)
    dst_sht = dst_wb.sheets.active
    # データが入力されている最終行を取得
    last_row = dst_sht.range(dst_diff_col + str(dst_sht.cells.last_cell.row)).end('up').row
    dst_diff_list = dst_sht.range(dst_diff_col+'1:'+dst_diff_col+str(last_row)).value
    set_list  = [""] * len(dst_diff_list)

    # 値を比較
    d_cnt = 0
    cal_val_Echk = False
    for d_val in dst_diff_list:
        s_cnt = 0
        for s_val in src_diff_list:
            if d_val == s_val:
                if get_list[s_cnt] is not None:
                    # 計算する値が入力されていたら計算実行
                    if len(cal_val) != 0:
                        # 値が数字に変換できるなら計算を実行
                        result,sc_val = try_parse(get_list[s_cnt])
                        if result:                        
                            if "+" in cal_val:
                                result,c_val = try_parse(cal_val.replace("+",""))
                                if result:
                                    sc_val = sc_val + c_val
                                else:
                                    cal_val_Echk = True
                            elif "-" in cal_val:
                                result,c_val = try_parse(cal_val.replace("-",""))
                                if result:
                                    sc_val = sc_val - c_val
                                else:
                                    cal_val_Echk = True
                            elif "*" in cal_val:
                                result,c_val = try_parse(cal_val.replace("*",""))
                                if result:
                                    sc_val = sc_val * c_val
                                else:
                                    cal_val_Echk = True
                            elif "/" in cal_val:
                                result,c_val = try_parse(cal_val.replace("/",""))
                                if result:
                                    sc_val = sc_val / c_val
                                else:
                                    cal_val_Echk = True
                            else:
                                cal_val_Echk = True
                                
                            sc_val = round(sc_val,1)

                            # リードタイム計算を加工　.0は非表示0.5以下はすべて0.5に切り上げ
                            if ".0" in str(sc_val):
                                sc_val = str(sc_val).replace(".0","")
                            elif ".9" in str(sc_val):
                                sc_val = str(round(sc_val,0)).replace(".0","")
                            elif ".8" in str(sc_val):
                                sc_val = str(round(sc_val,0)).replace(".0","")
                            elif ".7" in str(sc_val):
                                sc_val = str(round(sc_val,0)).replace(".0","")
                            elif ".6" in str(sc_val):
                                sc_val = str(round(sc_val,0)).replace(".0","")
                            elif ".4" in str(sc_val):
                                sc_val = str(sc_val).replace(".4",".5")
                            elif ".3" in str(sc_val):
                                sc_val = str(sc_val).replace(".3",".5")
                            elif ".2" in str(sc_val):
                                sc_val = str(sc_val).replace(".2",".5")
                            elif ".1" in str(sc_val):
                                sc_val = str(sc_val).replace(".1",".5")
                        else:
                            sc_val = get_list[s_cnt]

                        if cal_val_Echk:
                            tkinter.messagebox.showinfo('Excelデータコピープログラム','計算する値の入力が正しくありません。\n処理を終了します。')
                            app.quit()
                            exit()
                    else:
                        sc_val = str(get_list[s_cnt])
                    if len(add_val) != 0:
                        sc_val = str(sc_val) + add_val
                    set_list[d_cnt] = sc_val
                break
            s_cnt += 1
        d_cnt += 1
            
    # データの比較が完了したらExcelに書き込み
    dst_sht.range(set_col+'1').options(transpose=True).value = set_list

    # 変更を保存
    dst_wb.save()

    tkinter.messagebox.showinfo('Excelファイル比較プログラム',"データコピーが完了しました。")

except Exception as e:
    tkinter.messagebox.showerror('致命的なエラー', f"処理中にエラーが発生しました: {e}")

    # 現在の例外情報を含むTracebackオブジェクトを取得
    exc_type, exc_obj, exc_tb = sys.exc_info() 
    
    # tracebackオブジェクトから、スタックトレースの最後のフレーム（エラーが発生した場所）を取得
    # tb_lineno は、そのフレームでの行番号を示します。
    last_frame = traceback.extract_tb(exc_tb)[-1]
    
    file_name = last_frame.filename
    line_number = last_frame.lineno
    function_name = last_frame.name
    
    print("--- エラー詳細 ---")
    print(f"エラー内容: {e}")
    print(f"ファイル名: {file_name}")
    print(f"関数名: {function_name}")
    print(f"エラー行数: {line_number}")
finally:
    # Excelのプロセスを終了
    if 'src_wb' in locals(): src_wb.close()
    if 'dst_wb' in locals(): dst_wb.close()
    if app: app.quit()