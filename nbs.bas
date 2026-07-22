Attribute VB_Name = "nbs"
Option Explicit

Sub NBS_FX()
    frmNBS.Show
End Sub

Public Sub LoadNBSRates(DateFrom As String, DateTo As String, CurrencyName As String)

    Dim URL As String, CurCode As String
    Dim ws As Worksheet
    Dim http As Object, html As Object
    Dim tbl As Object, rowEl As Object, cellEl As Object
    Dim r As Long, c As Long
    Dim raw As String, parsed As Variant

    Select Case UCase(Trim(CurrencyName))
        Case "EUR": CurCode = "978"
        Case "USD": CurCode = "840"
        Case "GBP": CurCode = "826"
        Case "CHF": CurCode = "756"
        Case Else
            MsgBox "Unsupported currency: " & CurrencyName, vbExclamation
            Exit Sub
    End Select

    URL = "https://webappcenter.nbs.rs/ExchangeRateWebApp/ExchangeRate/IndexPeriod?" & _
          "isSearchExecuted=true" & _
          "&DateFrom=" & DateFrom & _
          "&DateTo=" & DateTo & _
          "&CurrencyCode=" & CurCode & _
          "&ExchangeRateListTypeID=3" & _
          "&WorkingDays=2"

    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "GET", URL, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.send

    If http.Status <> 200 Then
        MsgBox "Download failed. Status: " & http.Status, vbExclamation
        Exit Sub
    End If

    Set html = CreateObject("HTMLFile")
    html.body.innerHTML = http.responseText

    Set ws = ActiveSheet
    Application.ScreenUpdating = False
    ws.Cells.Clear

    Dim tables As Object
    Set tables = html.getElementsByTagName("table")

    If tables.Length = 0 Then
        MsgBox "No table found on NBS page.", vbExclamation
        Application.ScreenUpdating = True
        Exit Sub
    End If

    Set tbl = tables(0)
    r = 1

    For Each rowEl In tbl.Rows
        c = 1
        For Each cellEl In rowEl.Cells
            raw = Trim(cellEl.innerText)
            parsed = ParseValue(raw, r)
            ws.Cells(r, c).Value = parsed
            c = c + 1
        Next cellEl
        r = r + 1
    Next rowEl

    'Format header
    With ws.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 241)
    End With

    'Format middle rate column (find column "Srednji" / "Middle")
    Dim lastCol As Long, i As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To lastCol
        Dim h As String
        h = LCase(CStr(ws.Cells(1, i).Value))
        If InStr(h, "srednj") > 0 Or InStr(h, "middle") > 0 _
           Or InStr(h, "kupovn") > 0 Or InStr(h, "prodajn") > 0 _
           Or InStr(h, "buying") > 0 Or InStr(h, "selling") > 0 Then
            ws.Columns(i).NumberFormat = "#,##0.0000"
        End If
    Next i

    ws.Columns.AutoFit
    Application.ScreenUpdating = True

    MsgBox "NBS rates loaded successfully. " & (r - 2) & " rows imported.", vbInformation
End Sub

Private Function ParseValue(s As String, rowIdx As Long) As Variant
    Dim t As String, i As Long, ch As String
    t = Trim(Replace(s, Chr(160), " "))
    t = Trim(t)

    'Header ostaje tekst
    If rowIdx = 1 Or Len(t) = 0 Then
        ParseValue = t
        Exit Function
    End If

    '--- Detekcija datuma: d.m.yyyy ili dd.mm.yyyy (sa ili bez taèke na kraju) ---
    Dim tt As String
    tt = t
    If Right(tt, 1) = "." Then tt = Left(tt, Len(tt) - 1)

    Dim parts() As String
    parts = Split(tt, ".")

    If UBound(parts) = 2 Then
        Dim dayP As String, monP As String, yrP As String
        dayP = Trim(parts(0)): monP = Trim(parts(1)): yrP = Trim(parts(2))

        If IsNumeric(dayP) And IsNumeric(monP) And IsNumeric(yrP) Then
            If Len(yrP) = 4 And CInt(dayP) >= 1 And CInt(dayP) <= 31 _
                          And CInt(monP) >= 1 And CInt(monP) <= 12 Then
                On Error Resume Next
                Dim dVal As Date
                dVal = DateSerial(CInt(yrP), CInt(monP), CInt(dayP))
                If Err.Number = 0 Then
                    ParseValue = dVal
                    Err.Clear
                    Exit Function
                End If
                On Error GoTo 0
            End If
        End If
    End If

    '--- Provera da li je numerièka vrednost (samo cifre, taèka, zarez, minus) ---
    Dim isNumLike As Boolean
    isNumLike = Len(t) > 0
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If Not (ch Like "[0-9]" Or ch = "." Or ch = "," Or ch = "-") Then
            isNumLike = False
            Exit For
        End If
    Next i

    If Not isNumLike Then
        ParseValue = s
        Exit Function
    End If

    '--- Normalizacija: NBS uvek koristi taèku kao decimalu, bez hiljadu separatora ---
    Dim norm As String
    norm = Replace(t, ",", ".")

    'Manuelna konverzija (nezavisna od lokala)
    Dim dotPos As Long, ip As String, dp As String
    dotPos = InStr(norm, ".")
    On Error Resume Next
    If dotPos > 0 Then
        ip = Left(norm, dotPos - 1)
        dp = Mid(norm, dotPos + 1)
        If ip = "" Then ip = "0"
        If ip = "-" Then ip = "-0"
        Dim intVal As Double, decVal As Double
        intVal = CDbl(ip)
        decVal = CDbl(dp) / (10 ^ Len(dp))
        If intVal < 0 Then
            ParseValue = intVal - decVal
        Else
            ParseValue = intVal + decVal
        End If
        If Err.Number <> 0 Then ParseValue = s
    Else
        ParseValue = CDbl(norm)
        If Err.Number <> 0 Then ParseValue = s
    End If
    On Error GoTo 0
End Function

