VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Sub Create_Disbursement_Mail()

    Dim OutApp As Object
    Dim OutMail As Object
    Dim wdDoc As Object
    Dim ws As Worksheet
    Dim rng As Range

    '=====================================
    ' Overview Sheet
    '=====================================
    Set ws = ThisWorkbook.Sheets("overview")

    'Change this range as required
    Set rng = ws.Range("A1:r200")

    '=====================================
    'Copy Range
    '=====================================
    rng.Copy

    '=====================================
    'Open Outlook
    '=====================================
    On Error Resume Next
    Set OutApp = GetObject(, "Outlook.Application")

    If OutApp Is Nothing Then
        Set OutApp = CreateObject("Outlook.Application")
    End If

    On Error GoTo 0

    Set OutMail = OutApp.CreateItem(0)

    With OutMail

        .To = "imrankhan785675@gmail.com"
        .CC = "thasneemnisha@gmail.com"    'Change if needed

        .Subject = "Daily Disbursement Report - " & Format(Date, "dd-mmm-yyyy")

        .Display

    End With

    '=====================================
    'Word Editor
    '=====================================
    Set wdDoc = OutMail.GetInspector.WordEditor

    wdDoc.Range.InsertAfter "Dear Team," & vbCrLf & vbCrLf
    wdDoc.Range.InsertAfter "Please find below today's Disbursement Summary." & vbCrLf & vbCrLf

    wdDoc.Application.Selection.EndKey 6
    wdDoc.Application.Selection.Paste

    wdDoc.Application.Selection.TypeParagraph
    wdDoc.Application.Selection.TypeParagraph

    wdDoc.Application.Selection.TypeParagraph
    wdDoc.Application.Selection.TypeParagraph

    wdDoc.Application.Selection.TypeText "Regards,"
    wdDoc.Application.Selection.TypeParagraph
    wdDoc.Application.Selection.TypeText "Imran"

    '=====================================
    'Attach Workbook
    '=====================================
    OutMail.Attachments.Add ThisWorkbook.FullName

    MsgBox "Draft Mail Created Successfully."

End Sub

