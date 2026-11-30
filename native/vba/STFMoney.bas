Option Explicit

Public Function STF_ParseMoney(ByVal raw As String, ByRef whole As String, ByRef cents As String) As Currency
    Dim value As String, pos As Long, fraction As String, i As Long, c As String
    value = Trim$(Replace(raw, ",", "."))
    pos = InStr(value, ".")
    If pos > 0 Then
        whole = Left$(value, pos - 1): fraction = Mid$(value, pos + 1)
        If Len(fraction) < 1 Or Len(fraction) > 2 Then STF_Fail "В сумме допускается один или два знака после запятой."
    Else
        whole = value: fraction = ""
    End If
    If Len(whole) = 0 Or Len(whole) > 12 Then STF_Fail "Сумма должна быть от 0 до 999999999999,99."
    If Len(whole) > 1 And Left$(whole, 1) = "0" Then STF_Fail "Уберите ведущие нули в сумме."
    For i = 1 To Len(whole & fraction)
        c = Mid$(whole & fraction, i, 1)
        If InStr(1, "0123456789", c, vbBinaryCompare) = 0 Then STF_Fail "Введите сумму цифрами без пробелов, знаков валюты и разделителей тысяч."
    Next i
    cents = Left$(fraction & "00", 2)
    STF_ParseMoney = CCur(whole) + CCur(CLng(cents)) / 100@
End Function

Private Function STF_Plural(ByVal value As Long, ByVal one As String, ByVal few As String, ByVal many As String) As String
    Dim n As Long
    n = value Mod 100
    If n >= 11 And n <= 14 Then
        STF_Plural = many
    ElseIf n Mod 10 = 1 Then
        STF_Plural = one
    ElseIf n Mod 10 >= 2 And n Mod 10 <= 4 Then
        STF_Plural = few
    Else
        STF_Plural = many
    End If
End Function

Private Function STF_Group(ByVal value As Long, ByVal female As Boolean) As String
    Dim ones As Variant, teens As Variant, tens As Variant, hundreds As Variant, text As String, n As Long
    ones = Split("|один|два|три|четыре|пять|шесть|семь|восемь|девять", "|")
    teens = Split("десять|одиннадцать|двенадцать|тринадцать|четырнадцать|пятнадцать|шестнадцать|семнадцать|восемнадцать|девятнадцать", "|")
    tens = Split("||двадцать|тридцать|сорок|пятьдесят|шестьдесят|семьдесят|восемьдесят|девяносто", "|")
    hundreds = Split("|сто|двести|триста|четыреста|пятьсот|шестьсот|семьсот|восемьсот|девятьсот", "|")
    text = hundreds(value \ 100)
    n = value Mod 100
    If n >= 10 And n <= 19 Then
        text = text & " " & teens(n - 10)
    Else
        text = text & " " & tens(n \ 10)
        n = n Mod 10
        If female And n = 1 Then
            text = text & " одна"
        ElseIf female And n = 2 Then
            text = text & " две"
        Else
            text = text & " " & ones(n)
        End If
    End If
    STF_Group = Trim$(Replace(text, "  ", " "))
End Function

Public Function STF_MoneyWords(ByVal raw As String, ByVal currencyCode As String) As String
    Dim whole As String, cents As String, amount As Currency, padded As String
    Dim i As Long, n As Long, text As String, scaleWord As String, last As Long
    amount = STF_ParseMoney(raw, whole, cents)
    currencyCode = UCase$(Trim$(currencyCode))
    If currencyCode <> "BYN" And currencyCode <> "RUB" Then STF_Fail "Поддерживаются валюты BYN и RUB."
    padded = Right$(String$(12, "0") & whole, 12)
    For i = 0 To 3
        n = CLng(Mid$(padded, i * 3 + 1, 3))
        If n <> 0 Then
            scaleWord = ""
            Select Case i
                Case 0: scaleWord = STF_Plural(n, "миллиард", "миллиарда", "миллиардов")
                Case 1: scaleWord = STF_Plural(n, "миллион", "миллиона", "миллионов")
                Case 2: scaleWord = STF_Plural(n, "тысяча", "тысячи", "тысяч")
            End Select
            text = text & " " & STF_Group(n, i = 2)
            If Len(scaleWord) > 0 Then text = text & " " & scaleWord
        End If
    Next i
    If Len(Trim$(text)) = 0 Then text = "ноль"
    last = CLng(Right$(padded, 3))
    If currencyCode = "BYN" Then
        text = Trim$(text) & " " & STF_Plural(last, "белорусский рубль", "белорусских рубля", "белорусских рублей")
    Else
        text = Trim$(text) & " " & STF_Plural(last, "российский рубль", "российских рубля", "российских рублей")
    End If
    STF_MoneyWords = text & " " & cents & " " & STF_Plural(CLng(cents), "копейка", "копейки", "копеек")
End Function
