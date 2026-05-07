Attribute VB_Name = "Module1"
Option Explicit
Public stock_limit As Integer, is_sell() As Boolean, twenty_fee_given() As Boolean

Function Def_stock_limit()
    stock_limit = 5 '持股最多數量
End Function

Sub 更新股價()
    
    Def_stock_limit
    
    Dim RegEx As Object
    Set RegEx = CreateObject("VBScript.RegExp")
    Dim allMatches As Object
    Dim i, j As Integer
    Dim option_num As String
    
    For i = 4 To stock_limit + 3
    
        If Range("D" & i).Value = "" Or Range("D" & i).Value = 0 Then
                
                Range("I" & i).Value = ""
                
            Else
    
                Dim hReq As Object
                Set hReq = CreateObject("MSXML2.XMLHTTP")
                Dim strUrl As String
            
                ' 先找台股代號字串，條件是4個數字或5個數字或4個數字加尾碼字元或5個數字加尾碼字元
                RegEx.Pattern = "(\d{4,5}\w?)"
                Set allMatches = RegEx.Execute(Range("D" & i).Value)
                
                ' 如果台股沒找到，找美股
                If allMatches.Count = 0 Then
                    ' 找美股代號字串，只有大寫英文字母
                    RegEx.Pattern = "([A-Z]+)"
                    Set allMatches = RegEx.Execute(Range("D" & i).Value)
                End If
                
                ' 有找到股號，上網抓即時成交價
                If allMatches.Count <> 0 Then
                    option_num = allMatches.Item(0).Value
                         
                    strUrl = "https://tw.stock.yahoo.com/_td-stock/api/resource/StockServices.stockList;symbols=" & option_num
                    
                    With hReq
                        .Open "GET", strUrl, False
                        .setRequestHeader "Content-Type", "application/json; charset=utf-8"
                        .setRequestHeader "Cache-Control", "no-store"
                        .setRequestHeader "Pragma", "no-cache"
                        .setRequestHeader "If-Modified-Since", "Sat, 1 Jan 2000 00:00:00 GMT"
                        .send
                    End With
                    
                    ' 找成交價字串 ("price":"47.00")
                    RegEx.Pattern = """price"":{""raw"":""\d+\.?\d+"""
                    
                    Set allMatches = RegEx.Execute(hReq.responsetext)
                    
                    Dim ary() As String
                    Dim final_price As Double
                    
                    If allMatches.Count = 0 Then
                        MsgBox option_num + " 股價更新失敗"
                    Else
                        ary = Split(allMatches.Item(0).Value, ":")
                        final_price = Replace(ary(2), Chr(34), "")
                        Range("I" & i).Value = final_price
                    End If
                    
                End If
        
                Set hReq = Nothing
        End If
    Next i
    
    '更新日期
    Range("A1").Value = Date
    
End Sub

Sub 初始化下單()
        
    Def_stock_limit
    
    Range("M" & stock_limit + 9 & ":M" & stock_limit * 2 + 8).Value = Range("O4" & ":O" & stock_limit + 3).Value
    Range("N" & stock_limit + 9 & ":N" & stock_limit * 2 + 8).Value = Range("I4" & ":I" & stock_limit + 3).Value

End Sub

Sub 清空下單()
    
    Def_stock_limit
    
    Range("M" & stock_limit + 9 & ":M" & stock_limit * 2 + 8).Value = ""
    Range("N" & stock_limit + 9 & ":N" & stock_limit * 2 + 8).Value = ""
    
End Sub

Sub 自動計算()

    Def_stock_limit
    
    Application.ScreenUpdating = False '暫停畫面更新
    Dim i As Integer, check_error As Boolean, orginal_cash As String, total_percentage As Double, final_check As Boolean, Min_Per_Diff As Double, Min_Per_Diff_stock As Integer, Min_price As Double, Min_price_stock As Integer, Max_Per_Diff As Double, Max_Per_Diff_stock As Integer, limited_Max_stock_price As Double, limited_Max_stock As Integer
    Dim orginal_stock_num() As Long, orginal_stock_cost() As Double
    ReDim orginal_stock_num(stock_limit), orginal_stock_cost(stock_limit), count_stock_num(stock_limit), count_stock_cost(stock_limit), is_sell(stock_limit), twenty_fee_given(stock_limit)
        
    '檢查輸入錯誤
    check_error = False
    If WorksheetFunction.CountA(Range("D4:D" & stock_limit + 3)) = 0 Then '檢查股票是否全為空
        check_error = True
        MsgBox "尚未輸入任何股票！"
    End If
    
    For i = 0 To stock_limit - 1 '檢查資料完整性
        If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then
                '有填股號
                If Range("I" & i + 4).Value = "" Then '檢查股價
                    check_error = True
                    MsgBox "股價尚未輸入完全！"
                End If
            Else
                '無填股號
                If Range("E" & i + 4).Value <> 0 And Range("E" & i + 4).Value <> "" Then '檢查股數
                    check_error = True
                    MsgBox "有股數無股號！"
                End If
                If Range("F" & i + 4).Value <> 0 And Range("F" & i + 4).Value <> "" Then '檢查成本
                    check_error = True
                    MsgBox "有成本無股號！"
                End If
                If Range("I" & i + 4).Value <> 0 And Range("I" & i + 4).Value <> "" Then '檢查股價
                    check_error = True
                    MsgBox "有股價無股號！"
                End If
                If Range("M" & i + 4).Value > 0 Then '檢查預計比重
                    check_error = True
                    MsgBox "有預計比重無股號！"
                End If
        End If
    Next i
    
    total_percentage = WorksheetFunction.Sum(Range("M4:M" & stock_limit + 3).Value)
    If Round(total_percentage, 3) > 1 Then  '檢查預計比重總和是否大於100%,用四捨五入去除double數值殘值
        check_error = True
        MsgBox "預計持股比重總和大於100%！"
    End If
    
    For i = 0 To stock_limit - 1 '檢查預計比重是否有輸入負數
        If Range("M" & i + 4).Value < 0 Then
            check_error = True
            MsgBox "預計持股比重不能為負數！"
            Exit For
        End If
    Next i
            
    If Not check_error Then  '檢查預計比重總和是否大於100%
        
        '紀錄原股數、成本，計算預計比重總和
        For i = 0 To stock_limit - 1
            orginal_stock_num(i) = Range("E" & i + 4).Value
            orginal_stock_cost(i) = Range("F" & i + 4).Value
            If Range("N" & i + 4).Value < 0 Then '紀錄買進賣出
                    is_sell(i) = True
                Else
                    is_sell(i) = False
            End If
            twenty_fee_given(i) = True '設定20元手續費
        Next i
        orginal_cash = Range("B8").Formula
        
        Do '雙層運算

            Call Sim_trade '模擬交易
            
            '填上結果,回復原狀
            For i = 0 To stock_limit - 1
                If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then '排除空白
                    '填上最終結果
                    Range("M" & i + stock_limit + 9).Value = Range("E" & i + 4).Value - orginal_stock_num(i)
                    Range("N" & i + stock_limit + 9).Value = Range("I" & i + 4).Value
                    '回復初始股數、成本
                    Range("E" & i + 4).Value = orginal_stock_num(i)
                    Range("F" & i + 4).Value = orginal_stock_cost(i)
                End If
            Next i
            '回復初始現金
            Range("B8").Formula = orginal_cash
            
            '試結果,先算成本再算股數
            For i = 0 To stock_limit - 1
                If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then '排除空白
                    If Range("M" & i + stock_limit + 9).Value > 0 Then '加買時重新計算成本
                        Range("F" & i + 4).Value = (Range("E" & i + 4).Value * Range("F" & i + 4).Value + Range("M" & i + stock_limit + 9).Value * Range("N" & i + stock_limit + 9).Value) / (Range("E" & i + 4).Value + Range("M" & i + stock_limit + 9).Value)
                    End If
                    Range("E" & i + 4).Value = Range("E" & i + 4).Value + Range("M" & i + stock_limit + 9).Value '加股數
                End If
            Next i
            Range("B8").Value = Range("O" & stock_limit * 2 + 9).Value
            
            '檢查比重、加碼股數
            final_check = True
            For i = 0 To stock_limit - 1
                If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then '非空白才檢查
                    If Abs(Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value) > 0.001 And Range("O" & i + 4).Value <> 0 Then final_check = False  '誤差大於0.1%且加碼股數不等於0則繼續運算
                End If
            Next i
            
        Loop Until final_check
        
        '多餘現金處理
        Do While Range("B8").Value - Range("E" & stock_limit * 2 + 10).Value * (1 - total_percentage) > 0 '目前現金和預期現金的差距
            Min_Per_Diff = 0 '設定最大
            For i = 0 To stock_limit - 1 '找出比重差距最小者來調節
                If Min_Per_Diff > Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value Then
                    Min_Per_Diff = Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value
                    Min_Per_Diff_stock = i
                End If
            Next i
            Range("E" & Min_Per_Diff_stock + 4).Value = Range("E" & Min_Per_Diff_stock + 4).Value + 1 '加1股
            Range("F" & Min_Per_Diff_stock + 4).Value = (Range("E" & Min_Per_Diff_stock + 4).Value * Range("F" & Min_Per_Diff_stock + 4).Value + Range("I" & Min_Per_Diff_stock + 4).Value) / (Range("E" & Min_Per_Diff_stock + 4).Value + 1) '重新計算成本
            Range("M" & Min_Per_Diff_stock + stock_limit + 9).Value = Range("M" & Min_Per_Diff_stock + stock_limit + 9).Value + 1
            If Range("M" & Min_Per_Diff_stock + stock_limit + 9).Value > 0 Then
                    Range("B8").Value = Range("B8").Value - Range("I" & Min_Per_Diff_stock + 4).Value * (1 + Range("B5").Value) '多買,扣除手續費
                Else
                    Range("B8").Value = Range("B8").Value - Range("I" & Min_Per_Diff_stock + 4).Value '少賣
            End If
        Loop
        
        '現金小於0處理
        Do While Range("B8").Value - Range("E" & stock_limit * 2 + 10).Value * (1 - total_percentage) < 0 '目前現金和預期現金的差距
            Max_Per_Diff = 0 '設定最大
            For i = 0 To stock_limit - 1 '找出比重差距最大者來調節
                If Max_Per_Diff < Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value Then
                    Max_Per_Diff = Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value
                    Max_Per_Diff_stock = i
                End If
            Next i
            Range("E" & Max_Per_Diff_stock + 4).Value = Range("E" & Max_Per_Diff_stock + 4).Value - 1 '減1股
            Range("M" & Max_Per_Diff_stock + stock_limit + 9).Value = Range("M" & Max_Per_Diff_stock + stock_limit + 9).Value - 1
            If Range("M" & Min_Per_Diff_stock + stock_limit + 9).Value < 0 Then
                    Range("B8").Value = Range("B8").Value + Range("I" & Max_Per_Diff_stock + 4).Value * (1 + Range("B5").Value) '多賣,扣除手續費
                Else
                    Range("B8").Value = Range("B8").Value + Range("I" & Max_Per_Diff_stock + 4).Value '少買
            End If
        Loop
                                           
        '回復原狀
        For i = 0 To stock_limit - 1
            '回復初始股數、成本
            Range("E" & i + 4).Value = orginal_stock_num(i)
            Range("F" & i + 4).Value = orginal_stock_cost(i)
        Next i
        '回復初始現金
        Range("B8").Formula = orginal_cash
        
        '預計比重100%時零錢處理
        Min_price = 9999
        For i = 0 To stock_limit - 1 '找出股價最小者
            If Min_price > Range("I" & i + 4).Value And Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then
                Min_price = Range("I" & i + 4).Value
                Min_price_stock = i
            End If
        Next i
        If total_percentage = 1 Then
            Do While Range("O" & stock_limit * 2 + 9).Value >= Min_price
                limited_Max_stock_price = 0
                For i = 0 To stock_limit - 1 '找出股價小於現金中最大者來調節
                    If Range("I" & i + 4).Value <= Range("O" & stock_limit * 2 + 9).Value And limited_Max_stock_price < Range("I" & i + 4).Value Then
                        limited_Max_stock_price = Range("I" & i + 4).Value
                        limited_Max_stock = i
                    End If
                Next i
                Range("M" & limited_Max_stock + stock_limit + 9).Value = Range("M" & limited_Max_stock + stock_limit + 9).Value + 1 '加1股
            Loop
        End If
        
        '手續費誤差造成現金小於0處理
        Do While Range("O" & stock_limit * 2 + 9).Value < 0 '用股價最小者來調節
            Range("M" & Min_price_stock + stock_limit + 9).Value = Range("M" & Min_price_stock + stock_limit + 9).Value - 1 '減1股
        Loop
                        
    End If
    Application.ScreenUpdating = True '開啟畫面更新
over:
End Sub

Function Sim_trade()

    Dim i As Integer, check As Boolean

    '遞迴運算
    Do
        '初始化
        For i = 0 To stock_limit - 1
            '股數
            If Range("M" & i + 4).Value = 0 And Range("E" & i + 4).Value <> 0 Then '預計比重為0%且股數不為零，特別處理
                    Range("M" & i + stock_limit + 9).Value = -Range("E" & i + 4).Value
                Else
                    If Abs(Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value) < 0.001 Then
                            Range("M" & i + stock_limit + 9).Value = 0 '比重誤差小於0.1%，股數設為0
                        Else
                            Range("M" & i + stock_limit + 9).Value = Range("O" & i + 4).Value
                            '檢查賣出股數大於原股數
                            If is_sell(i) And Range("M" & i + stock_limit + 9).Value < 0 And Range("F" & i + 4).Value > Range("I" & i + 4).Value Then   '原本是賣出時，且報酬率為負數時，賣出特別設定
                                Range("M" & i + stock_limit + 9).Value = -Round(Range("E" & i + 4).Value * 0.01, 0) '1%慢慢賣
                            End If
                    End If
            End If
            '股價
            Range("N" & i + stock_limit + 9).Value = Range("I" & i + 4).Value
        Next i
        
        '填上股數與成本
        For i = 0 To stock_limit - 1
            If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then '排除空白
                '試結果,先算成本再算股數
                If Range("M" & i + stock_limit + 9).Value > 0 Then '加買時重新計算成本
                    Range("F" & i + 4).Value = (Range("E" & i + 4).Value * Range("F" & i + 4).Value + Range("M" & i + stock_limit + 9).Value * Range("N" & i + stock_limit + 9).Value) / (Range("E" & i + 4).Value + Range("M" & i + stock_limit + 9).Value)
                End If
                Range("E" & i + 4).Value = Range("E" & i + 4).Value + Range("M" & i + stock_limit + 9).Value '加股數
            End If
        Next i
        
        '填上現金
        Range("B8").Value = Range("O" & stock_limit * 2 + 9).Value
        
        '檢查最低20元手續費，如果扣過則加回來
        For i = 0 To stock_limit - 1
            If Range("M" & i + stock_limit + 9).Value <> 0 And Range("M" & i + stock_limit + 9).Value * Range("N" & i + stock_limit + 9).Value * Range("B5").Value < 20 Then '手續費小於20元
                If twenty_fee_given(i) Then
                        '扣過了，代表重複扣,加回20元
                        Range("B8").Value = Range("B8").Value + 20
                    Else
                        '沒扣過
                        twenty_fee_given(i) = True
                End If
            End If
        Next i

        '檢查比重
        check = True
        For i = 0 To stock_limit - 1
            If Range("D" & i + 4).Value <> 0 And Range("D" & i + 4).Value <> "" Then '非空白才檢查
                If Abs(Range("F" & i + stock_limit + 9).Value - Range("M" & i + 4).Value) > 0.001 Then check = False '誤差大於0.1%則繼續運算
            End If
        Next i

        '檢查加買股數是否全為0
        If check = False Then
            check = True
            For i = 0 To stock_limit - 1
                If Range("M" & i + stock_limit + 9).Value <> 0 And Range("M" & i + stock_limit + 9).Value <> "" Then check = False
            Next i
        End If

    Loop Until check

End Function
