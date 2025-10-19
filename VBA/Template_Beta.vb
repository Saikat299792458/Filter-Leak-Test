Option Explicit

Public timeDelta As Double
Public minutesPart As Long
Public secondsPart As Long
Public sav As Boolean
Public targetTracker As String
Public prevTracker As String

Private Sub Document_Open()
    Dim fso As Object
    Dim destPath As String
    Dim fileName As String
    
    targetTracker = ThisDocument.Path & "\Filter Leakage Test Tracker (Fill Finish) - From July.xlsx"
    prevTracker = ThisDocument.Path & "\Previous\x Previous Fill Finish HEPA 2025.xlsx"
    
    ' Create Backup
    fileName = "Filter Leakage Test Tracker (PRD) from july_" & Format(Now, "yyyy-mm-dd_hh-nn-ss") & ".xlsx"
    destPath = ThisDocument.Path & "\Tracker_DB\" & fileName
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile targetTracker, destPath, True   ' True = overwrite if exists
End Sub


Sub FillFromPrev(ByVal searchValue As String)
    'Fills table using previous tracker
    Dim foundRange As Excel.Range
    Dim i As Long
    Dim lastCol As Long
    Dim rowValues() As Variant
    Dim name As String
    Dim TestDate As Date
    Dim NextDate As Date
    Dim wbR As Excel.Workbook
    Dim wsR As Excel.Worksheet
    Dim excelAppR As Excel.Application
    
     ' Start Excel (early binding)
    Set excelAppR = New Excel.Application
    With excelAppR
        .Visible = False
        .DisplayAlerts = False
        .ScreenUpdating = False
    End With
    ' Open the workbook
    Set wbR = excelAppR.Workbooks.Open(prevTracker)
    Set wsR = wbR.Worksheets("Sheet 1")

    ' Find the search value in column G (7)
    Set foundRange = wsR.Columns(7).Find(What:=searchValue, _
                                        LookIn:=Excel.XlFindLookIn.xlValues, _
                                        LookAt:=Excel.XlLookAt.xlWhole)

    If foundRange Is Nothing Then
        FillFromPrev = False
        Exit Sub
    End If

    ' Get last used column in that row
    lastCol = wsR.Cells(foundRange.Row, wsR.Columns.Count).End(Excel.xlToLeft).Column

    ' Collect row values into array
    ReDim rowValues(1 To lastCol)
    For i = 1 To lastCol
        rowValues(i) = wsR.Cells(foundRange.Row, i).Value
    Next i
    
    TestDate = rowValues(10)
    NextDate = rowValues(13)
    timeDelta = DateDiff("m", TestDate, NextDate)

    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(2, 1), "Room Name:", " " & CStr(NzValue(rowValues(4)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(2, 2), "Room ID:", " " & CStr(NzValue(rowValues(3)))
    If Left(rowValues(6), 3) = "AHU" Then
        name = "Air Handling Unit"
    ElseIf Left(rowValues(6), 3) = "LAF" Then
        name = "Laminar Air Flow Unit"
    ElseIf Left(rowValues(6), 3) = "BSC" Then
        name = "Bio Safety Cabinet"
    ElseIf Left(rowValues(6), 3) = "DPB" Then
        name = "Dynamic Pass Box"
    ElseIf Left(rowValues(6), 3) = "LAF" Then
        name = "Laminar Air Flow Unit"
    ElseIf Left(rowValues(6), 3) = "DHS" Then
        name = "Dry Heat Sterilizer"
    ElseIf Left(rowValues(6), 3) = "HCB" Then
        name = "HEPA Cabinet"
    ElseIf Left(rowValues(6), 3) = "CLD" Then
        name = "Cold Room (2-8)°C"
    Else
        name = "NA"
    End If
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(3, 1), "System/Equipment Name:", " " & name
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(3, 2), "System/Equipment ID:", " " & CStr(NzValue(rowValues(5)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(5, 2), "", CStr(NzValue(rowValues(8))) 'Filter Grade
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(5, 4), "", CStr(NzValue(rowValues(9)) * 100) 'Efficiency
    
    ' Closes the excel files
    wbR.Close SaveChanges:=False
    excelAppR.Quit
    Set wsR = Nothing
    Set wbR = Nothing
    Set excelAppR = Nothing
    FillFromPrev = True
End Sub

Sub FillFromNew(ByVal searchValue As String)
    'Fills table using previous tracker
    Dim foundRange As Excel.Range
    Dim i As Long
    Dim lastCol As Long
    Dim rowValues() As Variant
    Dim name As String
    Dim TestDate As Date
    Dim NextDate As Date
    Dim wbR As Excel.Workbook
    Dim wsR As Excel.Worksheet
    Dim excelAppR As Excel.Application
    
     ' Start Excel (early binding)
    Set excelAppR = New Excel.Application
    With excelAppR
        .Visible = False
        .DisplayAlerts = False
        .ScreenUpdating = False
    End With
    ' Open the workbook
    Set wbR = excelAppR.Workbooks.Open( _
        ThisDocument.Path & "\Previous\x Previous Fill Finish HEPA 2025.xlsx")
    Set wsR = wbR.Worksheets("Sheet 1")

    ' Find the search value in column G (7)
    Set foundRange = wsR.Columns(7).Find(What:=searchValue, _
                                        LookIn:=Excel.XlFindLookIn.xlValues, _
                                        LookAt:=Excel.XlLookAt.xlWhole)

    If foundRange Is Nothing Then
        'FillFromNew = False
        Exit Sub
    End If

    ' Get last used column in that row
    lastCol = wsR.Cells(foundRange.Row, wsR.Columns.Count).End(Excel.xlToLeft).Column

    ' Collect row values into array
    ReDim rowValues(1 To lastCol)
    For i = 1 To lastCol
        rowValues(i) = wsR.Cells(foundRange.Row, i).Value
    Next i
    
    TestDate = rowValues(10)
    NextDate = rowValues(13)
    timeDelta = DateDiff("m", TestDate, NextDate)

    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(2, 1), "Room Name:", " " & CStr(NzValue(rowValues(3)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(2, 2), "Room ID:", " " & CStr(NzValue(rowValues(4)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(3, 1), "System/Equipment Name:", " " & CStr(NzValue(rowValues(5)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(3, 2), "System/Equipment ID:", " " & CStr(NzValue(rowValues(6)))
    ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(5, 2), "", CStr(NzValue(rowValues(10))) 'Filter Grade
    'ReplaceCellWithFormattedText ActiveDocument.Tables(4).Cell(5, 4), "", CStr(NzValue(rowValues(11)) * 100) 'Efficiency
    Dim cc As ContentControl
    Set cc = ActiveDocument.SelectContentControlsByTitle("FltSize")(1)
    cc.Range.Text = CStr(NzValue(rowValues(10)))
    Call UpdateFirstTime(UCase(cc.Range.Text))
    
    ' Closes the excel files
    wbR.Close SaveChanges:=False
    excelAppR.Quit
    Set wsR = Nothing
    Set wbR = Nothing
    Set excelAppR = Nothing
    'FillFromNew = True
End Sub


Public Sub ReplaceCellWithFormattedText(tCell As Cell, boldText As String, normalText As String)
    Dim r As Range
    
    ' Clear the cell completely
    tCell.Range.Text = ""
    
    ' Reset range (exclude the end-of-cell marker)
    Set r = tCell.Range
    r.End = r.End - 1
    ' Insert bold part
    r.InsertAfter boldText
    r.Start = r.End - Len(boldText)
    r.Font.Bold = True
    r.Font.Size = 10
    
    ' Move to end of cell for normal part
    r.Collapse wdCollapseEnd
    
    ' Insert normal part
    r.InsertAfter normalText
    r.Start = r.End - Len(normalText)
    r.Font.Bold = False
    r.Font.Size = 10
End Sub



' Small helper to avoid Null -> error when converting Excel values
Private Function NzValue(v As Variant) As Variant
    If IsError(v) Then
        NzValue = ""
    ElseIf IsNull(v) Then
        NzValue = ""
    ElseIf IsEmpty(v) Then
        NzValue = ""
    Else
        NzValue = v
    End If
End Function

Sub FileSave()
    Dim savePath As String
    Dim original As String
    Dim newDoc As Document
    Dim cc As ContentControl
    Set cc = ActiveDocument.SelectContentControlsByTitle("FltID")(1)
    If cc.Range.Text <> "Enter Filter ID." Then
        sav = True
        Call ExportTableValuesToExcel(cc.Range.Text)
        If sav = True Then
            savePath = ThisDocument.Path & "\" & cc.Range.Text & ".docx"
            original = ThisDocument.FullName
            ThisDocument.SaveAs2 fileName:=savePath, FileFormat:=wdFormatXMLDocument
            Set newDoc = Documents.Open(fileName:=original, Visible:=True)
            newDoc.ActiveWindow.WindowState = wdWindowStateMinimize
            MsgBox "Document was saved as: " & FullName, vbInformation
        Else
            MsgBox "The Filter is Up to Date", vbCritical
        End If
    Else
        ThisDocument.Save
    End If
End Sub

Function CeilingMath(ByVal num As Double, Optional ByVal significance As Double = 1) As Double
    ' VBA doesn’t have CEILING.MATH, so we implement it
    If significance = 0 Then significance = 1
    CeilingMath = significance * -Int(-num / significance)
End Function

Sub UpdateFirstTime(ByVal rawtext As String)
    Dim parts() As String
    parts = Split(rawtext, "X")
    
    If UBound(parts) = 2 Then
        Dim L3 As Double
        Dim txt As String
        Dim newText As String
        Dim re As Object
        Dim l As Double, w As Double, div As Double
        Dim cc As ContentControl
        l = Val(parts(0))
        w = Val(parts(1))
        Set cc = ActiveDocument.SelectContentControlsByTitle("Remarks")(1)
    
        ' Step 1: Perform calculations
        L3 = CeilingMath((l / 50) * CeilingMath(w / 70))
        minutesPart = Int(L3 / 60)
        secondsPart = L3 Mod 60
        
        Set re = CreateObject("VBScript.RegExp")
        re.Pattern = "filter is\s+\d+\s+min\s+\d+\s+sec"
        re.IgnoreCase = True
        
        ' Build replacement
        Dim replacement As String
        replacement = "filter is " & minutesPart & " min " & secondsPart & " sec"
        
        ' Replace only that part
        newText = re.Replace(cc.Range.Text, replacement)
        cc.Range.Text = newText
    End If
End Sub


Private Sub Document_ContentControlOnExit(ByVal ContentControl As ContentControl, Cancel As Boolean)
    ' Check if this is the specific control
    If ContentControl.Title = "FltID" Then
        Dim searchValue As String
        searchValue = Trim(ContentControl.Range.Text)

        If searchValue = "" Then
            MsgBox "The selected cell is empty. Please enter a value to search for.", vbExclamation, "No Search Value"
            Exit Sub
        End If
        
        Call FillFromNew(searchValue)
        'FillFromPrev (searchValue)
    ElseIf ContentControl.Title = "FltSize" Then
        Call UpdateFirstTime(UCase(ContentControl.Range.Text))
       
    ElseIf ContentControl.Title = "TestDate" Then
        Dim newDate As Date
        Dim curDate As Date
        curDate = CDate(Replace(ContentControl.Range.Text, ".", "/"))
        newDate = DateAdd("m", timeDelta, curDate)
        ReplaceCellWithFormattedText Me.Tables(5).Cell(10, 2), "Due Date: ", Format(newDate, "dd.mm.yyyy")
    End If
End Sub

Private Sub Document_ContentControlOnEnter(ByVal ContentControl As ContentControl)
    Dim newText As String
    Dim re As Object
    
    ' Only fire for the specific CC
    If ContentControl.Title = "Remarks" Then
        ' Collect info
        frmTwoValues.Show
        If frmTwoValues.txtMin.Text <> "" And frmTwoValues.txtSec.Text <> "" Then

            Set re = CreateObject("VBScript.RegExp")
            re.Pattern = "scanned for\s+\d+\s+min\s+\d+\s+sec"
            re.IgnoreCase = True
            
            ' Build replacement
            Dim replacement As String
            replacement = "scanned for " & Trim(frmTwoValues.txtMin.Text) & " min " & Trim(frmTwoValues.txtSec.Text) & " sec"
            
            ' Replace only that part
            newText = re.Replace(ContentControl.Range.Text, replacement)
            ContentControl.Range.Text = newText
        End If
        Unload frmTwoValues
    End If
End Sub


Sub ExportTableValuesToExcel(ByVal ID As String)
    Dim foundRange As Excel.Range
    Dim cc As ContentControl
    Dim index As Long
    Dim xDate As Date
    Dim excelApp As Excel.Application
    Dim wb As Excel.Workbook
    Dim ws As Excel.Worksheet
    
    ' Start Excel
    Set excelApp = New Excel.Application
    excelApp.Visible = True
    
    ' Open workbook (change path!)
    Set wb = excelApp.Workbooks.Open(targetTracker)
    Set ws = wb.Sheets("Sheet 1") ' If not named properly, subscript out of range error
    
    Set cc = ActiveDocument.SelectContentControlsByTitle("TestDate").Item(1)
    xDate = CDate(Replace(cc.Range.Text, ".", "/"))
    
    
    ' Find the search value in column G (7)
    Set foundRange = ws.Columns(7).Find(What:=ID, _
                                        LookIn:=Excel.XlFindLookIn.xlValues, _
                                        LookAt:=Excel.XlLookAt.xlWhole)

    If foundRange Is Nothing Then
        ' ID doesn't exist in the new tracker
        index = ws.Cells(ws.Rows.Count, 1).End(Excel.xlUp).Row + 1

        ws.Cells(index, 1).Value = ws.Cells(index - 1, 1) + 1
        ws.Cells(index, 2).Value = "VBS"
        ws.Cells(index, 3).Value = Replace(CleanCellText(ActiveDocument.Tables(4).Cell(2, 1).Range.Text), "Room Name: ", "")
        ws.Cells(index, 4).Value = Replace(CleanCellText(ActiveDocument.Tables(4).Cell(2, 2).Range.Text), "Room ID: ", "")
        ws.Cells(index, 5).Value = Replace(CleanCellText(ActiveDocument.Tables(4).Cell(3, 1).Range.Text), "System/Equipment Name: ", "")
        ws.Cells(index, 6).Value = Replace(CleanCellText(ActiveDocument.Tables(4).Cell(3, 2).Range.Text), "System/Equipment ID: ", "")
        ws.Cells(index, 7).Value = ID
        Set cc = ActiveDocument.SelectContentControlsByTitle("FltSize")(1)
        ws.Cells(index, 8).Value = cc.Range.Text ' Add User mistake handling here
        ws.Cells(index, 9).Value = Format$(minutesPart, "00") & ":" & Format$(secondsPart, "00")
        ws.Cells(index, 10).Value = CleanCellText(ActiveDocument.Tables(4).Cell(5, 2).Range.Text)
        ws.Cells(index, 11).Value = ActiveDocument.Tables(4).Cell(5, 4).Range.Text & "%"
        Dim temp As String
        temp = ws.Cells(index - 1, 17).Value
        ws.Cells(index, 17).Value = Left(temp, 8) & ws.Cells(index, 1).Value & Right(temp, 8)
        
        ws.Rows(index - 1).Copy
        ws.Rows(index).Select
        ws.Rows(index).PasteSpecial Paste:=xlPasteFormats
        excelApp.CutCopyMode = False
    Else
        ' ID already exists
        index = foundRange.Row
        If ws.Cells(index, 12).Value = xDate Then
            sav = False
            Exit Sub
        End If
        Dim pmet As Long
        pmet = Val(Mid(ws.Cells(index, 17).Value, 13, 2)) + 1
        ws.Cells(index, 17).Value = Left(ws.Cells(index, 17).Value, 12) & Format$(pmet, "00") & Right(ws.Cells(index, 17).Value, 5)
    End If
    
    Dim strDate As String
    
    ws.Cells(index, 12).Value = xDate
    ws.Cells(index, 13).Value = "Pass"
    strDate = Replace(ActiveDocument.Tables(5).Cell(10, 2).Range.Text, "Due Date: ", "")
    xDate = CDate(Replace(CleanCellText(strDate), ".", "/"))
    ws.Cells(index, 15).Value = xDate
    If xDate > Date Then
        ws.Cells(index, 16).Value = "No"
    Else
        ws.Cells(index, 16).Value = "Yes"
    End If
    xDate = DateAdd("m", -1, xDate)
    ws.Cells(index, 14).Value = xDate
    
    ReplaceCellWithFormattedText ActiveDocument.Tables(1).Cell(3, 1), "Certificate No: ", ws.Cells(index, 17).Value
    
    wb.Save
    wb.Close SaveChanges:=True
    'excelApp.Quit
    Set ws = Nothing
    Set wb = Nothing
    Set excelApp = Nothing
End Sub

' Helper to strip end-of-cell markers (Chr(7), vbCr, etc.)
Private Function CleanCellText(txt As String) As String
    CleanCellText = Replace(txt, Chr(13), "")
    CleanCellText = Replace(CleanCellText, Chr(7), "")
End Function
