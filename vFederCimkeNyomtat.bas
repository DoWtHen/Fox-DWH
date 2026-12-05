Attribute VB_Name = "vFederCimkeNyomtat"
Option Explicit

Sub NyomtatoNev()
' DoWtHen Makró 2026.12.05
' Foxconn segédlet
' Nyomtató név megjelenítése
' Copolit segítségével

    MsgBox Application.ActivePrinter

End Sub


Sub ZebraCimkeNyomtatas()
' DoWtHen Makró 2026.12.05
' Foxconn segédlet
' Feeder aktiv cella nyomtatása
' Copolit segítségével
' ez még a C oszlopot nézi NE HASZNÁLD !!!

    Dim wsForras As Worksheet
    Dim wbTemp As Workbook
    Dim wsTemp As Worksheet

    Dim AktSor As Long
    Dim Szoveg As String

    Dim Db As Long
    Dim Valasz As VbMsgBoxResult

    Dim RegiNyomtato As String
    Dim ZebraNyomtato As String

    Dim BetuMeret As Long

    On Error GoTo Hiba

    Set wsForras = ActiveSheet

    AktSor = ActiveCell.row
    Szoveg = Trim(wsForras.Cells(AktSor, "A").Text)

    If Szoveg = "" Then
        MsgBox "Az aktív sor A oszlopa üres!", vbExclamation
        Exit Sub
    End If

    Valasz = MsgBox( _
        "Több példányt szeretnél nyomtatni?" & vbCrLf & vbCrLf & _
        "IGEN = C oszlop szerinti darabszám" & vbCrLf & _
        "NEM = 1 példány", _
        vbYesNo + vbQuestion, _
        "Zebra címkenyomtatás")

    If Valasz = vbYes Then

        Db = WorksheetFunction.RoundUp( _
                val(wsForras.Cells(AktSor, "C").Value), 0)

        If Db < 1 Then Db = 1

    Else

        Db = 1

    End If

    Select Case Len(Szoveg)

        Case Is <= 10
            BetuMeret = 20

        Case Is <= 20
            BetuMeret = 18

        Case Is <= 30
            BetuMeret = 16

        Case Else
            BetuMeret = 14

    End Select

    Set wbTemp = Workbooks.Add(xlWBATWorksheet)
    Set wsTemp = wbTemp.Worksheets(1)

    With wsTemp

        .Cells.Clear

        .Range("A1").Value = Szoveg

        .Columns("A").ColumnWidth = 25
        .Rows("1").RowHeight = 120

        With .Range("A1")

            .Font.Name = "Arial"
            .Font.Size = BetuMeret
            .Font.Bold = True

            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter

            .Interior.Pattern = xlNone

            .Borders.LineStyle = xlNone

            .WrapText = True

        End With

        .PageSetup.PrintArea = "$A$1"

        With .PageSetup

            .Zoom = False

            .FitToPagesWide = 1
            .FitToPagesTall = 1

            .LeftMargin = 0
            .RightMargin = 0
            .TopMargin = 0
            .BottomMargin = 0

            .CenterHorizontally = True
            .CenterVertically = True

        End With

    End With

    RegiNyomtato = Application.ActivePrinter

    ' Itt kell majd a tényleges Zebra név
    ' Bullzip PDF Printer a(z) Ne01: kimeneten
    'ZebraNyomtato = "Hukom056 on Ne01:"
    ZebraNyomtato = "Bullzip PDF Printer a(z) Ne01: kimeneten"

    Application.ActivePrinter = ZebraNyomtato

    wsTemp.PrintOut Copies:=Db

    Application.ActivePrinter = RegiNyomtato

    wbTemp.Close SaveChanges:=False

    Exit Sub

Hiba:

    On Error Resume Next

    If Len(RegiNyomtato) > 0 Then
        Application.ActivePrinter = RegiNyomtato
    End If

    If Not wbTemp Is Nothing Then
        wbTemp.Close SaveChanges:=False
    End If

    MsgBox "Hiba történt: " & Err.Description, vbCritical

End Sub




Sub ZebraCimkeNyomtatas_ketto()
' DoWtHen Makró 2026.12.05
' Foxconn segédlet
' Feeder aktiv cella nyomtatása
' Módosított nyomtatási terület miatt
' Copolit segítségével

    Dim wsForras As Worksheet
    Dim wbTemp As Workbook
    Dim wsTemp As Worksheet

    Dim AktSor As Long
    Dim Szoveg As String

    Dim Db As Long
    Dim Valasz As VbMsgBoxResult

    Dim RegiNyomtato As String
    Dim ZebraNyomtato As String

    Dim BetuMeret As Long

    On Error GoTo Hiba

    Set wsForras = ActiveSheet

    AktSor = ActiveCell.row
    Szoveg = Trim(wsForras.Cells(AktSor, "A").Text)

    If Szoveg = "" Then
        MsgBox "Az aktív sor A oszlopa üres!", vbExclamation
        Exit Sub
    End If

    ' Példányszám meghatározása F oszlop alapján
    If IsNumeric(wsForras.Cells(AktSor, "F").Value) Then

        Db = Application.WorksheetFunction.RoundUp( _
                wsForras.Cells(AktSor, "F").Value, 0)

        If Db < 1 Then Db = 1

    Else

        Db = 1

    End If

    ' Felhasználói visszaigazolás
    Valasz = MsgBox( _
        "Címke adatai:" & vbCrLf & vbCrLf & _
        Szoveg & vbCrLf & vbCrLf & _
        "Javasolt nyomtatás: " & Db & " db" & vbCrLf & vbCrLf & _
        "Igen = " & Db & " db nyomtatása" & vbCrLf & _
        "Nem = 1 db nyomtatása" & vbCrLf & _
        "Mégse = Kilépés", _
        vbYesNoCancel + vbQuestion, _
        "Zebra címkenyomtatás")

    Select Case Valasz

        Case vbYes
            ' Db marad a számított érték

        Case vbNo
            Db = 1

        Case vbCancel
            Exit Sub

    End Select

    ' Betûméret automatikus igazítása
    Select Case Len(Szoveg)

        Case Is <= 10
            BetuMeret = 20

        Case Is <= 20
            BetuMeret = 18

        Case Is <= 30
            BetuMeret = 16

        Case Else
            BetuMeret = 14

    End Select

    ' Ideiglenes munkafüzet
    Set wbTemp = Workbooks.Add(xlWBATWorksheet)
    Set wsTemp = wbTemp.Worksheets(1)

    With wsTemp

        .Cells.Clear
        
        'Címke tájolás módosításához
        .Columns("A:C").ColumnWidth = 15
        .Rows("1:4").RowHeight = 35

        .Range("A1:C4").Merge

        With .Range("A1")

            .Value = Szoveg

            .Font.Name = "Arial"
            .Font.Size = BetuMeret
            .Font.Bold = True

            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter

            .WrapText = True

            .Borders.LineStyle = xlNone
            .Interior.Pattern = xlNone

        End With

        '.PageSetup.PrintArea = "$A$1:$C$4"
        .PageSetup.PrintArea = ""

        With .PageSetup

            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1

            .LeftMargin = 0
            .RightMargin = 0
            .TopMargin = 0
            .BottomMargin = 0

            .CenterHorizontally = True
            .CenterVertically = True

        End With

    End With

    ' Aktuális nyomtató mentése
    RegiNyomtato = Application.ActivePrinter

    ' Zebra nyomtató neve
    ' Bullzip PDF Printer a(z) Ne01: kimeneten
    'ZebraNyomtato = "Hukom056 on Ne01:"
    ZebraNyomtato = "Bullzip PDF Printer a(z) Ne01: kimeneten"

    Application.ActivePrinter = ZebraNyomtato

    ' Nyomtatás
    wsTemp.PrintOut Copies:=Db
    

    ' Visszaállítás
    Application.ActivePrinter = RegiNyomtato

    wbTemp.Close SaveChanges:=False

    Exit Sub

Hiba:

    On Error Resume Next

    If Len(RegiNyomtato) > 0 Then
        Application.ActivePrinter = RegiNyomtato
    End If

    If Not wbTemp Is Nothing Then
        wbTemp.Close SaveChanges:=False
    End If

    MsgBox "Hiba történt:" & vbCrLf & Err.Description, vbCritical

End Sub

