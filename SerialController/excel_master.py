# -*- coding: utf-8 -*-

import sys, io
import pandas as pd
import glob
import cv2
from PIL import Image
import pathlib
import time
import datetime
import openpyxl
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.styles import PatternFill, Border, Side, Alignment, Protection, Font

Excel_book = None
sheet_book = None

def Reload_sheet(Book=None, Sheet=None, save=True):
    global Excel_book
    global sheet_book
    if save:
        try:
            Excel_book.save(Book)
        except:
            print('エクセルを読み込んだオブジェクトが見つかりません')

    Excel_book = openpyxl.load_workbook(Book)
    try:
        sheet_book = Excel_book[Sheet]  # sheet 一番左の場合は[0]でも可能？
    except:
        print('シートが見つかりません')
    # シートを取得 シート名は完全一致
    return Excel_book, sheet_book

def Add_excelsheet(book='test.xlsx',sheet='Sheet1',input_data=[],nowtime=True,log=False):
    global Excel_book
    global sheet_book
    if not input_data:
        print('入力データがありませんでした')
        return

    Reload_sheet(book,sheet,save=False)
    max_row = sheet_book.max_row + 1
    if log:
        print('最大行数：',max_row)
        print('データ入力数：',len(input_data))

    count = 1
    for data in input_data:
        try:
            data = int(data) # 数値ならば数値に変換する int
        except:
            try:
                data = float(data) # 数値ならば数値に変換する float
            except:
                if not (type(data) == 'str'):
                    data = str(data)
        # print(max_row,count,data)
        sheet_book.cell(row=max_row,column=count).value = data
        count += 1 # リスト内が重複していても挿入できるようにカウント

    if nowtime:
        # 一番右側の列に時間を挿入
        Reload_sheet(book, sheet, save=True)
        max_col = sheet_book.max_column
        now = datetime.datetime.now()
        Date = now.strftime('%H：%M')
        sheet_book.cell(row=max_row,column=max_col).value = f'{Date}'

    # セルの大きさ調整
    Reload_sheet(book, sheet, save=True)
    for col in sheet_book.columns:
        max_length = 0
        column = col[0].column_letter

        for cell in col:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))

        if column == 'C':
            adjusted_width = max_length * 1.9
        else:
            adjusted_width = max_length * 2.3
        
        if log:
            print(column,max_length,adjusted_width)
        sheet_book.column_dimensions[column].width = int(adjusted_width)

        Reload_sheet(book, sheet, save=True)

    print('Add_excelsheet -> excelに記録されました！')
    return True


def insert_img(ExcelName:str,img_dir=None, w_shrink=1, h_shrink=1,img_position='A1'):
    # 画像オブジェクト作成
    try:
        img = Image.open(img_dir)
    except:
        img = img_dir

    # オリジナル画像の幅・高さ確認
    width, height = img.size

    # リサイズ
    img_resize = img.resize((int(width / w_shrink), int(height / h_shrink)))

    # Excelファイル読込
    workbook = openpyxl.load_workbook(ExcelName)
    sheet = workbook.active

    # 画像を選択 & 挿入  img_position A1など
    img_to_excel = openpyxl.drawing.image.Image(img_resize)
    sheet.add_image(img_to_excel, img_position)

    # 保存
    workbook.save(ExcelName)

    print("画像挿入完了: " + str(os.path.basename(img_dir)))

# 開始地点からターゲットが出てくるまで読み込む関数
def Cell_acquisition(sheet,target=None,row_i=1,col_i=1,row_move=False,col_move=False,read_num=None):
    count = 1
    cell_result = []
    while not sheet.cell(row=row_i,column=col_i).value == target:
        cell_result.append(sheet.cell(row=row_i,column=col_i).value)  # (1,1)から選択
        if row_move:
            row_i += 1
        if col_move:
            col_i += 1
        count += 1
        if read_num and (count > read_num):
            break
    return cell_result


# ターゲットを検索する関数
def Cell_searching(sheet=None,target=None,row_i=1,row_move=False,col_i = 1,col_move=False,position=False):
    count = 1
    while not sheet.cell(row=row_i,column=col_i).value == target:
        if row_move:
            row_i += 1
        if col_move:
            col_i += 1
        count += 1
    cell_result = sheet.cell(row=row_i,column=col_i).value
    if position:
        return cell_result,row_i,col_i
    else:
        return cell_result


# 指定セルから下に位置する数値を空のセルが出てくるまで取り出す
def Output_element(book:str,sheet:str,row=1,col=1):
    global Excel_book
    global sheet_book
    Excel_book = openpyxl.load_workbook(book)
    sb = Excel_book[sheet]

    cell_result = Cell_acquisition(sheet=sb,row_i=row,col_i=col,row_move=False,col_move=True,read_num=2)
    print(cell_result,type(cell_result[0]))

    any_element = 7256
    element_result2 = []
    for index, element in enumerate(cell_result):
        if element == any_element:
            element_result = Cell_acquisition(sheet=sb,row_i=row + 1,col_i=col + index,row_move=True,col_move=False)
            element_result.insert(0, sheet_book.cell(row=row - 1,column=col + index).value)
            element_result2.append(element_result)

    print(element_result2)

# グラフを指定位置に作成する関数(開発中)
def Graph():
    '''
    複数のファイルから特定の要素番号があるデータを取り出す

    取り出したデータを別のエクセルに書き込む

    エクセルファイルを読み込んで、excel内でグラフを作る ※グラフの表示位置も指定したい

    '''

    workBook = openpyxl.load_workbook('Test_book2.xlsx')
    sheet = workBook.active
    # シートを取得 シート名は完全一致
    #sheet = workBook['Sheet1']

    chart = ScatterChart()
    # グラフの大きさを調整する
    chart.width = 18     # デフォルト(15cm)
    chart.height = 10    # デフォルト(7cm)

    chart.title = "Scatter Chart"           # メインタイトル
    chart.x_axis.title = 'X軸のタイトル'      # X軸のタイトル
    chart.y_axis.title = 'Y軸のタイトル'    # Y軸のタイトル


    # 系列のX軸の値の参照する
    X_values = Reference(sheet,min_col=3,min_row=5,max_col=3,max_row=14)
    # 列の範囲をforループする
    for i in range(4, 9):

        # 系列のY軸の値の参照する(系列名となる行も含めて参照する)
        Y_values = Reference(sheet,min_col=i,min_row=4,max_col=i,max_row=14)

        # 系列のデータをSeriesオブジェクトとして定義する
        series = Series(Y_values, X_values, title_from_data=True)
        
        # ‘plus’, ‘diamond’, ‘square’, ‘dash’, ‘dot’, ‘x’, ‘auto’, ‘circle’, ‘star’, ‘picture’, ‘triangle’
        series.marker.symbol = 'circle'
        series.marker.size = 7.0

        # Seriesコレクションに個々のSeriesオブジェクトを追加する
        chart.series.append(series)

    sheet.add_chart(chart,"C16") #グラフの位置指定

    workBook.save("Result_book.xlsx")

# 特定のセルと隣に位置するセル情報をリストとして出力する関数
def Output_status(book:str,sheet:str,pokemon=None,offset_row=0,offset_col=0,log=False):
    global Excel_book
    global sheet_book
    Reload_sheet(book,sheet,save=False)

    result = {}
    status_list =[]
    value = Cell_searching(sheet_book,target=pokemon,row_move=True,col_i=2,col_move=False,position=True)
    if log:
        print(value)

    for i in range(1,7):
        status_list.append(sheet_book.cell(row=value[1]+offset_row,column=value[2]+offset_col+i).value)

    result[pokemon] = status_list
    return result



# テスト用
# Add_excelsheet(book='DMA_result.xlsx',sheet='data',input_data=['tes','2','5.42'],nowtime=True,log=False)
