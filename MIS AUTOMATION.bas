Attribute VB_Name = "Module4"
Sub CopyData()

'Keyboard Shortcut: Ctrl+Shift+F

    Dim wbSource As Workbook
    Dim wbTarget As Workbook
    Dim wsSource As Worwksheet
    Dim wsTarget As Worksheet
    Dim LastRow As Long
    Dim i As Long
    Dim wsLoginSource As Worksheet
    Dim wsLoginTarget As Worksheet
    Dim LoginLastRow As Long
    Dim LoginNextRow As Long
    Dim DisbLastRow As Long
    Dim ws As Worksheet
    Dim pt As PivotTable
    Dim wsLog As Worksheet
    Dim LogNextRow As Long
    Dim LogLastRow As Long
    Dim wsDis As Worksheet
    Dim DisNextRow As Long
    Dim DisLastRow As Long
    Dim SourceLastRow As Long
    Dim wsCorp As Worksheet
    Dim CorpNextRow As Long
    Dim CorpLastRow As Long
   
    
    'Open Source File
    Set wbSource = Workbooks.Open("C:\Users\acer\Downloads\Disbursment - 19-01-2026.xlsx")
    Set wsSource = wbSource.Sheets("DISBURSEMENT")

    'Open Target File
    Set wbTarget = Workbooks.Open("C:\Users\acer\Downloads\Disbursement & Login MIS - TEMPLATE.xlsb")
    Set wsTarget = wbTarget.Sheets("DISBURSEMENT")

    'Find last row in source data
    LastRow = wsSource.Cells(wsSource.Rows.Count, "BH").End(xlUp).Row

    'Copy only A:F data
    wsTarget.Range("A2:F" & LastRow).Value = _
        wsSource.Range("A2:F" & LastRow).Value
         
    'Drag formulas from G2:BH2 down to last row
    If LastRow > 2 Then
        wsTarget.Range("G2:BH2").AutoFill _
            Destination:=wsTarget.Range("G2:BH" & LastRow)
    End If

 wsTarget.Range("H2:I" & LastRow).Value = _
        wsSource.Range("H2:I" & LastRow).Value
        
         wsTarget.Range("K2:O" & LastRow).Value = _
        wsSource.Range("K2:O" & LastRow).Value
        
         wsTarget.Range("T2:T" & LastRow).Value = _
        wsSource.Range("T2:T" & LastRow).Value
        
        wsTarget.Range("AP2:AP" & LastRow).Value = _
        wsSource.Range("AP2:AP" & LastRow).Value
        
        wsTarget.Range("AT2:AY" & LastRow).Value = _
        wsSource.Range("AT2:AY" & LastRow).Value
        
         wsTarget.Range("BG2:BG" & LastRow).Value = _
        wsSource.Range("BG2:BG" & LastRow).Value
        
        
For i = 2 To LastRow

    If Trim(wsTarget.Cells(i, "AM").Value) = "-" Then

        wsTarget.Cells(i, "AM").Value = "KUWY ID NOT GENERATED"
        wsTarget.Cells(i, "D").Value = "KUWY ID NOT GENERATED"

 ElseIf Trim(UCase(wsTarget.Cells(i, "AM").Value)) = "MANORANJAN MOHANTY" _
        And Trim(wsTarget.Cells(i, "AN").Value) = "" Then

        wsTarget.Cells(i, "D").Value = "KUWY ID NOT GENERATED"
        wsTarget.Cells(i, "AM").Value = "KUWY ID NOT GENERATED"
        
        ElseIf Trim(UCase(wsTarget.Cells(i, "AG").Value)) = "KWID NG" _
        And Trim(wsTarget.Cells(i, "AN").Value) = "" Then

        wsTarget.Cells(i, "D").Value = "KUWY ID NOT GENERATED"
        wsTarget.Cells(i, "AM").Value = "KUWY ID NOT GENERATED"
        
    End If
    

Next i

DisbLastRow = wsTarget.Cells(wsTarget.Rows.Count, "D").End(xlUp).Row

For i = 2 To DisbLastRow
    wsTarget.Cells(i, "A").Value = i - 1
Next i

  MsgBox "Data Copied and Formulas Filled Successfully"

'=================================
' LOGIN SHEET
'=================================

Set wsLoginSource = wbSource.Sheets("LOGIN")
Set wsLoginTarget = wbTarget.Sheets("LOGIN")

'Find last row using KUWY ID column B
LoginLastRow = wsLoginSource.Cells(wsLoginSource.Rows.Count, "B").End(xlUp).Row

'Copy KUWY ID (Column B)
wsLoginTarget.Range("B2:B" & LoginLastRow).Value = _
    wsLoginSource.Range("B2:B" & LoginLastRow).Value
    
'Drag formulas C:AI
If LoginLastRow > 2 Then
    wsLoginTarget.Range("C2:AI2").AutoFill _
        Destination:=wsLoginTarget.Range("C2:AI" & LoginLastRow)
End If

'Copy Lender Name (Column E)
wsLoginTarget.Range("E2:E" & LoginLastRow).Value = _
    wsLoginSource.Range("E2:E" & LoginLastRow).Value

LoginLastRow = wsLoginTarget.Cells(wsLoginTarget.Rows.Count, "B").End(xlUp).Row

With wsLoginTarget

    LoginLastRow = .Cells(.Rows.Count, "E").End(xlUp).Row

    .Range("A1:AI" & LoginLastRow).AutoFilter Field:=5, Criteria1:="PRIVATE LENDER"

    On Error Resume Next
    .AutoFilter.Range.Offset(1).EntireRow.Delete
    On Error GoTo 0

    .AutoFilterMode = False

End With

With wsLoginTarget

    LoginLastRow = .Cells(.Rows.Count, "F").End(xlUp).Row

    .Range("A1:AI" & LoginLastRow).AutoFilter _
        Field:=6, _
        Criteria1:=Array("#N/A", "DISBURSED", "DISBURSED SP", _
                         "DISBURSED NYD", "DISBURSED NYD SP"), _
        Operator:=xlFilterValues

    On Error Resume Next
    .AutoFilter.Range.Offset(1).EntireRow.Delete
    On Error GoTo 0

    .AutoFilterMode = False

End With

With wsLoginTarget

    LoginLastRow = .Cells(.Rows.Count, "B").End(xlUp).Row

    .Range("A1:AI" & LoginLastRow).AutoFilter Field:=28, Criteria1:="-"

    On Error Resume Next
    .AutoFilter.Range.Offset(1).EntireRow.Delete
    On Error GoTo 0

    .AutoFilterMode = False

End With


DisbLastRow = wsTarget.Cells(wsTarget.Rows.Count, "D").End(xlUp).Row

LoginNextRow = wsLoginTarget.Cells(wsLoginTarget.Rows.Count, "B").End(xlUp).Row + 1

'Copy KUWY ID (D -> B)
wsTarget.Range("D2:D" & DisbLastRow).SpecialCells(xlCellTypeVisible).Copy _
    Destination:=wsLoginTarget.Range("B" & LoginNextRow)

'Copy DISB LENDER (K -> E)
wsTarget.Range("K2:K" & DisbLastRow).SpecialCells(xlCellTypeVisible).Copy _
    Destination:=wsLoginTarget.Range("E" & LoginNextRow)

Application.CutCopyMode = False


LoginLastRow = wsLoginTarget.Cells(wsLoginTarget.Rows.Count, "B").End(xlUp).Row

If LoginLastRow > 2 Then

    'Drag C:D formulas
    wsLoginTarget.Range("C2:D2").AutoFill _
        Destination:=wsLoginTarget.Range("C2:D" & LoginLastRow)

    'Drag F:AI formulas
    wsLoginTarget.Range("F2:AI2").AutoFill _
        Destination:=wsLoginTarget.Range("F2:AI" & LoginLastRow)

End If

With wsLoginTarget

    LoginLastRow = .Cells(.Rows.Count, "B").End(xlUp).Row

    .Range("A1:AI" & LoginLastRow).AutoFilter Field:=2, Criteria1:="KUWY ID NOT GENERATED"

    On Error Resume Next
    .AutoFilter.Range.Offset(1).EntireRow.Delete
    On Error GoTo 0

    .AutoFilterMode = False

End With

With wsLoginTarget

    LoginLastRow = .Cells(.Rows.Count, "M").End(xlUp).Row

    .Range("A1:AI" & LoginLastRow).AutoFilter Field:=13, Criteria1:="NEW"

    On Error Resume Next
    .AutoFilter.Range.Offset(1).EntireRow.Delete
    On Error GoTo 0

    .AutoFilterMode = False

End With

For i = 2 To LastRow

    Select Case UCase(Trim(wsTarget.Cells(i, "U").Value))

        Case "URBAN MONEY PRIVATE LIMITED", _
             "PARVIOM TECHNOLOGIES PRIVATE LIMITED", _
             "ACKO TECHNOLOGY & SERVICES PRIVATE LIMITED"

            wsTarget.Cells(i, "AM").Value = "CORPORATE CHANNEL"
            wsTarget.Cells(i, "AZ").Value = "CORPORATE CHANNEL"
            wsTarget.Cells(i, "AK").Value = "CORPORATE CHANNEL"

    End Select

Next i

For i = 2 To LoginLastRow

    Select Case UCase(Trim(wsLoginTarget.Cells(i, "P").Value))

        Case "URBAN MONEY PRIVATE LIMITED", _
             "PARVIOM TECHNOLOGIES PRIVATE LIMITED", _
             "ACKO TECHNOLOGY & SERVICES PRIVATE LIMITED"

            wsLoginTarget.Cells(i, "AB").Value = "CORPORATE CHANNEL"
            wsLoginTarget.Cells(i, "AD").Value = "CORPORATE CHANNEL"
            wsLoginTarget.Cells(i, "AA").Value = "CORPORATE CHANNEL"

    End Select

Next i

LogLastRow = wsTarget.Cells(wsTarget.Rows.Count, "b").End(xlUp).Row

For i = 2 To LogLastRow
    wsTarget.Cells(i, "A").Value = i - 1
Next i

MsgBox "DISBURSEMENT and LOGIN Updated Successfully"



For Each ws In wbTarget.Worksheets
    For Each pt In ws.PivotTables
        pt.RefreshTable
    Next pt
Next ws

MsgBox "Pivot refresh Completed Successfully"



Set wsLog = wbTarget.Sheets("LOG")

LoginLastRow = wsLoginTarget.Cells(wsLoginTarget.Rows.Count, "B").End(xlUp).Row

LogNextRow = wsLog.Cells(wsLog.Rows.Count, "B").End(xlUp).Row + 1

'Filter ELIGIBLE cases
With wsLoginTarget

    .Range("A1:AI" & LoginLastRow).AutoFilter _
        Field:=35, Criteria1:="ELIGIBLE"

    .Range("B2:B" & LoginLastRow).SpecialCells(xlCellTypeVisible).Copy _
        Destination:=wsLog.Range("B" & LogNextRow)

    .AutoFilterMode = False

End With

'Drag formulas C:I
LogLastRow = wsLog.Cells(wsLog.Rows.Count, "B").End(xlUp).Row

If LogLastRow > 2 Then

    wsLog.Range("C2:I2").AutoFill _
        Destination:=wsLog.Range("C2:I" & LogLastRow)

End If

LoginLastRow = wsLoginTarget.Cells(wsLoginTarget.Rows.Count, "B").End(xlUp).Row

For i = 2 To LoginLastRow
    wsLoginTarget.Cells(i, "A").Value = i - 1
Next i



Set wsDis = wbTarget.Sheets("DIS")

SourceLastRow = wsTarget.Cells(wsTarget.Rows.Count, "D").End(xlUp).Row

DisNextRow = wsDis.Cells(wsDis.Rows.Count, "B").End(xlUp).Row + 1

With wsTarget

    'BE = ELIGIBLE
    .Range("A1:BE" & SourceLastRow).AutoFilter _
        Field:=57, Criteria1:="ELIGIBLE"

    'Copy KUWY ID (D)
    .Range("D2:D" & SourceLastRow).SpecialCells(xlCellTypeVisible).Copy _
        Destination:=wsDis.Range("B" & DisNextRow)

    .AutoFilterMode = False

End With

'Last row after paste
DisLastRow = wsDis.Cells(wsDis.Rows.Count, "B").End(xlUp).Row

'Drag formulas C:K
If DisLastRow > 2 Then

    wsDis.Range("C2:K2").AutoFill _
        Destination:=wsDis.Range("C2:K" & DisLastRow)

End If

DisLastRow = wsDis.Cells(wsDis.Rows.Count, "B").End(xlUp).Row

For i = 2 To DisLastRow
    wsDis.Cells(i, "A").Value = i - 1
Next i



Set wsCorp = wbTarget.Sheets("CORPORATE CHANNEL")

SourceLastRow = wsTarget.Cells(wsTarget.Rows.Count, "D").End(xlUp).Row

CorpNextRow = wsCorp.Cells(wsCorp.Rows.Count, "B").End(xlUp).Row + 1

With wsTarget

    'AM = CORPORATE CHANNEL
    .Range("A1:BH" & SourceLastRow).AutoFilter _
        Field:=39, Criteria1:="CORPORATE CHANNEL"

    'Copy KUWY ID
    .Range("D2:D" & SourceLastRow).SpecialCells(xlCellTypeVisible).Copy _
        Destination:=wsCorp.Range("B" & CorpNextRow)

    .AutoFilterMode = False

End With

CorpLastRow = wsCorp.Cells(wsCorp.Rows.Count, "B").End(xlUp).Row

'Serial No
wsCorp.Range("A2").Value = 1

If CorpLastRow > 2 Then

    wsCorp.Range("A2").AutoFill _
        Destination:=wsCorp.Range("A2:A" & CorpLastRow), _
        Type:=xlFillSeries

    'Drag formulas
    wsCorp.Range("C2:K2").AutoFill _
        Destination:=wsCorp.Range("C2:l" & CorpLastRow)

End If

CorpLastRow = wsCorp.Cells(wsCorp.Rows.Count, "B").End(xlUp).Row

For i = 2 To CorpLastRow
    wsCorp.Cells(i, "A").Value = i - 1
Next i

MsgBox "Minimal content is ready"

End Sub
