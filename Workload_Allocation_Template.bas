Attribute VB_Name = "Run"
Option Explicit
Sub SetupWorkbook()

Application.ScreenUpdating = False
Application.DisplayAlerts = False

Dim wb As Workbook
Dim start As Worksheet, ws As Worksheet, ts As Worksheet, sheet1 As Worksheet
Dim shp As Shape, cell As Range
    
Set wb = ThisWorkbook
    
'-----SETUP WORKLOAD SHEET-----
On Error Resume Next
Set ws = wb.Sheets("Workload")
On Error GoTo 0
    
If ws Is Nothing Then

    Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = "Workload"

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

End If

'-----SETUP TEAM SHEET-----
On Error Resume Next
Set ts = wb.Sheets("Team")
On Error GoTo 0
    
If ts Is Nothing Then

    Set ts = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ts.Name = "Team"

    'Add data
    ts.Range("A1").Value = "Target"
    ts.Range("A2").Value = "Category"
    ts.Range("A3").Value = "C01"
    ts.Range("A4").Value = "C02"
        
    ts.Range("B1").Value = "100"
    ts.Range("B2").Value = "Person1"
    ts.Range("B3").Value = "1"
    ts.Range("B4").Value = "0"
        
    ts.Range("C1").Value = "100"
    ts.Range("C2").Value = "Person2"
    ts.Range("C3").Value = "2"
    ts.Range("C4").Value = "1"
        
    'Format Team header
    With ts.Range("A1:A2")
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Interior.Color = RGB(16, 137, 128)
        'Add borders
        Call ApplyBorders(.Cells, RGB(11, 97, 91))
    End With
        
    'Freeze the first two rows and the first column
    ts.Activate
    ActiveWindow.FreezePanes = False
    ts.Range("B3").Select
    ActiveWindow.FreezePanes = True

End If

'-----SETUP START SHEET-----
On Error Resume Next
Set start = wb.Sheets("START")
On Error GoTo 0
    
If start Is Nothing Then

    Set start = wb.Sheets.Add(Before:=wb.Sheets(1))
    start.Name = "START"

    'Add data
    start.Range("A2").Value = "1"
    start.Range("A3").Value = "2"
    start.Range("A4").Value = "3"
    start.Range("A13").Value = "4"

    start.Range("B2").Value = "Enter the data into the Workload sheet. The first row should contain the headers."
    start.Range("B3").Value = "Update the team matrix. The first row should contain the team members' targets, the second row - team member's names, " & _
        "the column A - categories and the values - '1' for primary owner and '2' for secondary owner."
    start.Range("B4").Value = "Select the column headers. LineID is the line identificator, Date - date used for aging classification, Category - the same as in the team matrix, " & _
        "ForeignID - optional field used in one owner for each ForeignID rule (e.g. assign one team member to all the tickets of one user), " & _
        "Status - optional field which exclude the line from one owner for each ForeignID rule, Allocation - team member name."
        
    start.Range("B6").Value = "LineID"
    start.Range("B7").Value = "Date"
    start.Range("B8").Value = "Category"
    start.Range("B9").Value = "ForeignID"
    start.Range("B10").Value = "Status"
    start.Range("B11").Value = "Allocation"
        
    start.Range("B13").Value = "Run the macro to allocate the lines."

    'Format
    start.Activate
    ActiveWindow.DisplayGridlines = False
    start.Columns("B:C").ColumnWidth = 25
        
    With start.Range("A1:A15")
        .Font.Bold = True
        .Font.Color = RGB(16, 137, 128)
        .VerticalAlignment = xlTop
    End With
        
    With start.Range("B6:B11")
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Interior.Color = RGB(16, 137, 128)
        Call ApplyBorders(.Cells, RGB(11, 97, 91))
    End With
        
    Call ApplyBorders(start.Range("C6:C11"), RGB(11, 97, 91))

    With start.Range("B2:C2")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .MergeCells = True
    End With
    With start.Range("B3:C3")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .MergeCells = True
    End With
    With start.Range("B4:C4")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .MergeCells = True
    End With
    With start.Range("B13:C13")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .MergeCells = True
    End With
    
    start.Rows("2:2").RowHeight = 28
    start.Rows("3:3").RowHeight = 56
    start.Rows("4:4").RowHeight = 98
        
    'Add data validation lists referencing Workload header
    For Each cell In start.Range("C6:C11")
        With cell.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
            xlBetween, Formula1:="=Workload!$1:$1"
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowInput = True
            .ShowError = True
        End With
    Next cell

    'Create Allocation button
    Dim targetRange As Range
    Set targetRange = start.Range("B15")
        
    Set shp = start.Shapes.AddShape(msoShapeRectangle, _
                                    targetRange.Left, _
                                    targetRange.Top, _
                                    targetRange.Width, _
                                    targetRange.Height * 1.5)
                                        
    With shp
        .Name = "btnAllocation"
        .Fill.ForeColor.RGB = RGB(16, 137, 128)
        .Line.Visible = msoFalse
            
        'Format text
        With .TextFrame2
            .TextRange.Text = "Allocation"
            .TextRange.Font.Size = 11
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .HorizontalAnchor = msoAnchorCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
            
        'Shadow effect
        With .Shadow
            .Type = msoShadow21
            .Visible = msoTrue
            .Style = msoShadowStyleOuterShadow
            .Blur = 4
            .OffsetX = 2
            .OffsetY = 2
            .Transparency = 0.5
        End With
            
        'Assign macro WorkloadAllocation
        .OnAction = "WorkloadAllocation"
    End With
    
End If

'If the Sheet1 exists, delete it
On Error Resume Next
Set sheet1 = wb.Sheets("Sheet1")
On Error GoTo 0

If Not sheet1 Is Nothing Then
    sheet1.Delete
End If

start.Activate
start.Range("A1").Select
    
'-----SAVE THE WORKBOOK-----

Dim selectedPath As String, defaultFileName As String, fullSavePath As String
defaultFileName = "Workload_Allocation_Template_" & Format(Now, "yyyy-mm-dd_hhnn")
    
With Application.FileDialog(4)
    .Title = "Select a folder to save the workbook in"
    .AllowMultiSelect = False
    If .Show = -1 Then
        selectedPath = .SelectedItems(1)
    Else
        MsgBox "Workbook setup completed successfully, but the save was canceled. " & vbCrLf & _
           "Please save your workbook manually to preserve the changes.", _
           vbExclamation, "Setup Complete - Save Canceled"
        Application.ScreenUpdating = True
        Application.DisplayAlerts = True
        Exit Sub
    End If
End With
    
'Ensure path is correct
If Right(selectedPath, 1) <> "\" Then
    selectedPath = selectedPath & "\"
End If
    fullSavePath = selectedPath & defaultFileName & ".xlsb"
    
'Save the file as .xlsb
On Error GoTo SaveErrorHandler
wb.SaveAs Filename:=fullSavePath, fileformat:=50

MsgBox "Workbook successfully set up and saved to:" & vbCrLf & fullSavePath, _
       vbInformation, "Setup & Save Complete"
           
Application.ScreenUpdating = True
Application.DisplayAlerts = True
           
Exit Sub

SaveErrorHandler:
    MsgBox "Workbook setup completed successfully, but an error occurred while saving. " & vbCrLf & _
       "The file was not saved. Please check your folder permissions or save manually.", _
       vbCritical, "Setup Complete - Save Error"
       
End Sub

'Helper subroutine to apply all borders
Private Sub ApplyBorders(rng As Range, borderColor As Long)

Application.ScreenUpdating = False
Application.DisplayAlerts = False

Dim borderIdx As Variant, borderTypes As Variant
borderTypes = Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
    
On Error Resume Next
For Each borderIdx In borderTypes
    With rng.Borders(borderIdx)
        .LineStyle = xlContinuous
        .Color = borderColor
        .Weight = xlThin
    End With
Next borderIdx
On Error GoTo 0
End Sub

Sub WorkloadAllocation()

Application.ScreenUpdating = False
Application.DisplayAlerts = False

Dim wb As Workbook
Dim start As Worksheet, ts As Worksheet, ws As Worksheet, cs As Worksheet, summarySheet As Worksheet
Dim tsArr As Variant, wsArr As Variant, NamesArr As Variant, countingArr As Variant
Dim headers(1 To 6, 1 To 1) As Long
Dim headerr As Range

Dim headern As String, personName As String
Dim assignedPerson As String, foreignID As String
Dim tsCat As String, allocatedPerson As String
Dim uniqueKey As String, valB As String, valC As String
Dim keyCountingID As String, keyForeignID As String
Dim allocationVal As String

Dim teamscount As Long, categoriescount As Long, linescount As Long, columnscount As Long, countofprocesses As Long
Dim i As Long, j As Long, k As Long, l As Long, m As Long, p As Long
Dim matchCount As Long, existingRow As Long, targetVal As Long, alreadyAllocated As Long
Dim tobeallocated As Long, allocationlines As Long, totalUnallocated As Long

Dim valE As Double, valF As Double

Dim flg As Boolean
Dim answer As VbMsgBoxResult, answer2 As VbMsgBoxResult

Set wb = ThisWorkbook
Set start = wb.Sheets("START")
Set ws = wb.Sheets("Workload")
Set ts = wb.Sheets("Team")

answer = MsgBox("Are you sure you want to allocate the lines?", vbYesNo + vbQuestion, "Allocation")
If answer = vbNo Then
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub
End If

'-----Assign a column number to the headers array-----

    j = 6
    For j = 6 To 11
        headern = start.Cells(j, 3)
        Set headerr = ws.Range("1:1").Find(What:=headern, After:=ws.Range("A1"), _
                LookIn:=xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, _
                SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=False)
        If Not headerr Is Nothing Then
            headers(j - 5, 1) = headerr.Column
        End If
        
        If Len(Trim(CStr(headern))) = 0 Then
            headers(j - 5, 1) = 0
        End If
        
        If j <> 9 And j <> 10 And headers(j - 5, 1) = 0 Then
            MsgBox start.Cells(j, 2) & " column header not provided. Select the column header before running the macro.", _
                vbExclamation, "Provide data"
            Application.ScreenUpdating = True
            Application.DisplayAlerts = True
            Exit Sub
        End If
    Next j

'-----PREPARE TEAM'S DATA-----

'Read Team's data into an array
categoriescount = ts.Cells(ts.Rows.Count, 1).End(xlUp).Row
teamscount = ts.Cells(2, ts.Columns.Count).End(xlToLeft).Column
tsArr = ts.Range(ts.Cells(1, 1), ts.Cells(categoriescount, teamscount + 1)).Value2

'Calculate the count of primary owners
tsArr(2, teamscount + 1) = "count of primary owners"
For k = 3 To categoriescount
    tsArr(k, teamscount + 1) = 0
    For l = 2 To teamscount
        If tsArr(k, l) = 1 Then tsArr(k, teamscount + 1) = tsArr(k, teamscount + 1) + 1
    Next l
Next k

'-----PREPARE WORKLOAD DATA-----

linescount = ws.Cells(ws.Rows.Count, headers(1, 1)).End(xlUp).Row
columnscount = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

'Sort the Workload data for FIFO allocation
If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").AutoFilter

    ws.AutoFilter.Sort.SortFields.Clear
    'Sort by Date
    ws.AutoFilter.Sort.SortFields.Add2 _
        key:=ws.Columns(headers(2, 1)), SortOn:=xlSortOnValues, Order:=xlAscending, _
        DataOption:=xlSortNormal
    With ws.AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
'Sort by ForeignID
If headers(4, 1) > 0 Then
    ws.AutoFilter.Sort.SortFields.Add2 _
        key:=ws.Columns(headers(4, 1)), SortOn:=xlSortOnValues, Order:=xlAscending, _
        DataOption:=xlSortNormal
    With ws.AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
End If
    'Sort by Category
    ws.AutoFilter.Sort.SortFields.Add2 _
        key:=ws.Columns(headers(3, 1)), SortOn:=xlSortOnValues, Order:=xlAscending, _
        DataOption:=xlSortNormal
    With ws.AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    
'Remove Unallocated lines if they exist
    With ws.Range(ws.Cells(1, 1), ws.Cells(linescount, columnscount))
        .AutoFilter Field:=headers(1, 1), Criteria1:="Unallocated"
        On Error Resume Next
        'Without the header row
        .Offset(1, 0).Resize(.Rows.Count - 1).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
    End With
    ws.AutoFilterMode = False

'Read Workload data into an array
linescount = ws.Cells(ws.Rows.Count, headers(1, 1)).End(xlUp).Row
wsArr = ws.Range(ws.Cells(1, 1), ws.Cells(linescount, columnscount)).Value2
NamesArr = ws.Range(ws.Cells(1, headers(6, 1)), ws.Cells(linescount, headers(6, 1))).Value2

'-----PREPARE FOREIGNID REFERENCE DATA-----

'Check the owners accross the ForeignIDs - for 1 ForeignID per 1 owner rule
    'Create dictionary of the team members
    Dim dictTeamMembers As Object
    Set dictTeamMembers = CreateObject("Scripting.Dictionary")
    dictTeamMembers.CompareMode = 1

    For l = 2 To teamscount
        personName = Trim(CStr(tsArr(3, l)))
        If Len(personName) > 0 Then
            'Keep only the team members whose target is > 0
            If Val(tsArr(2, l)) > 0 Then
                dictTeamMembers(personName) = l + 7 'Store column number
            End If
        End If
    Next l

    'Create dictionary with unique ForeignIDs and team members with target assigned to them
If headers(4, 1) > 0 Then
    Dim dictForeignID As Object
    Set dictForeignID = CreateObject("Scripting.Dictionary")
    dictForeignID.CompareMode = 1

    For m = 2 To linescount
        'Allocation is not empty and Status is empty
        If Len(Trim(CStr(wsArr(m, headers(6, 1))))) > 0 And Len(Trim(CStr(wsArr(m, headers(5, 1))))) = 0 Then
            
            foreignID = Trim(CStr(wsArr(m, headers(4, 1))))
            assignedPerson = Trim(CStr(wsArr(m, headers(6, 1))))
            
            'If ForeignID is seen for the first time and the assigned person has target
            If Not dictForeignID.Exists(foreignID) Then
                If dictTeamMembers.Exists(assignedPerson) Then
                    dictForeignID.Add foreignID, dictTeamMembers(assignedPerson)
                End If
            End If
            
        End If
    Next m
End If
    
Set dictTeamMembers = Nothing
       
'-----PREPARE COUNTING ROWS DATA-----

'If the Counting sheet exists, delete it and then add it as the last sheet
On Error Resume Next
Set cs = wb.Sheets("Counting")
On Error GoTo 0

If Not cs Is Nothing Then
    cs.Delete
End If

Set cs = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
cs.Name = "Counting"
cs.Visible = False

    'Create lookup dictionary for the counts of the primary owners
    Dim dictCountOfPrimaryOwners As Object
    Set dictCountOfPrimaryOwners = CreateObject("Scripting.Dictionary")
    dictCountOfPrimaryOwners.CompareMode = 1

    For k = 3 To categoriescount
        tsCat = Trim(CStr(tsArr(k, 1)))
        If Len(tsCat) > 0 Then
            If Not dictCountOfPrimaryOwners.Exists(tsCat) Then
                dictCountOfPrimaryOwners.Add tsCat, tsArr(k, teamscount + 1)
            End If
        End If
    Next k

    'Copy aging and category into cs
    Dim dictCountingRow As Object
    Set dictCountingRow = CreateObject("Scripting.Dictionary")
    dictCountingRow.CompareMode = 1

    Dim CopyArr() As Variant
    ReDim CopyArr(1 To linescount, 1 To 8)

    matchCount = 0

    For m = 2 To linescount
        'Check if column Allocation is empty
        If Len(Trim(CStr(wsArr(m, headers(6, 1))))) = 0 Then

            valB = Val(wsArr(m, headers(2, 1)))
            valC = Trim(CStr(wsArr(m, headers(3, 1))))

            'Create a unique key combining both columns so that duplicates are not copied
            uniqueKey = valB & "|" & valC

            If Not dictCountingRow.Exists(uniqueKey) Then
                'First occurence of this combination
                matchCount = matchCount + 1
                
                'Add the row index
                dictCountingRow.Add uniqueKey, matchCount

                'Destination column A - id
                CopyArr(matchCount, 1) = valB & "|" & valC
                
                'Destination columns B and C - aging and category
                CopyArr(matchCount, 2) = valB
                CopyArr(matchCount, 3) = valC
                
                'Destination column D
                CopyArr(matchCount, 4) = Empty
                
                'Destination column E - count of lines
                CopyArr(matchCount, 5) = 1
                
                'Destination column F - count of primary owners
                If dictCountOfPrimaryOwners.Exists(valC) Then
                    CopyArr(matchCount, 6) = dictCountOfPrimaryOwners(valC)
                Else
                    CopyArr(matchCount, 6) = 0
                End If
                
                'Destination column G - allocation per owner
                CopyArr(matchCount, 7) = Empty
                
                'Destination column H - row number
                CopyArr(matchCount, 8) = matchCount + 3
            Else
                'Combination seen again
                existingRow = dictCountingRow(uniqueKey)
                CopyArr(existingRow, 5) = CopyArr(existingRow, 5) + 1
            End If

        End If
    Next m
    
Set dictCountOfPrimaryOwners = Nothing

    'Calculate allocation per owner
    For j = 1 To matchCount
        valE = Val(CopyArr(j, 5))
        valF = Val(CopyArr(j, 6))
        
        If valF > 0 Then
            CopyArr(j, 7) = Application.Round(valE / valF, 0)
        Else
            CopyArr(j, 7) = valE
        End If
    Next j

    'Write the unique combinations to the sheet
    If matchCount > 0 Then
        cs.Range("A4").Resize(matchCount, 8).Value2 = CopyArr
    End If
    Erase CopyArr
    countofprocesses = matchCount + 3

'-----PREPARE COUNTING COLUMNS DATA-----

'accummulate or not
answer2 = MsgBox("Do you want to accumulate the allocation and not reduce it by already assigned lines?", vbYesNo + vbQuestion, "Allocation")

    'If the user chose "No", count already allocated lines
    If answer2 = vbNo Then

        Dim dictAllocatedCounts As Object
        Set dictAllocatedCounts = CreateObject("Scripting.Dictionary")
        dictAllocatedCounts.CompareMode = 1
        
        For m = 2 To linescount
            allocatedPerson = Trim(CStr(wsArr(m, headers(6, 1))))
            If Len(allocatedPerson) > 0 Then
                dictAllocatedCounts(allocatedPerson) = dictAllocatedCounts(allocatedPerson) + 1
            End If
        Next m
    End If

'Write the team members' data into the cs
Dim ColumnsArr() As Variant
ReDim ColumnsArr(1 To 2, 1 To teamscount)
tobeallocated = 0

    For l = 2 To teamscount
        personName = Trim(CStr(tsArr(2, l)))
        targetVal = Val(tsArr(1, l))

        'If the user chose "No", reduce target
        If answer2 = vbNo Then
            If dictAllocatedCounts.Exists(personName) Then
                alreadyAllocated = dictAllocatedCounts(personName)
            Else
                alreadyAllocated = 0
            End If
            
            If targetVal > alreadyAllocated Then
                targetVal = targetVal - alreadyAllocated
            Else
                targetVal = 0
            End If
        End If

        ColumnsArr(1, l) = targetVal
        ColumnsArr(2, l) = tsArr(2, l)
        tobeallocated = tobeallocated + targetVal
    Next l

cs.Range(cs.Cells(2, 8), cs.Cells(3, teamscount + 7)).Value2 = ColumnsArr
Erase ColumnsArr
Set dictAllocatedCounts = Nothing

'Read cs into an array
countingArr = cs.Range(cs.Cells(1, 1), cs.Cells(countofprocesses, teamscount + 7))

'-----Calculate lines left for the ForeignID-----

If headers(4, 1) > 0 Then
    Dim dictLinesLeft As Object
    Set dictLinesLeft = CreateObject("Scripting.Dictionary")
    dictLinesLeft.CompareMode = 1
    
    'Loop backwards from bottom to top to calculate the cumulative count
    For m = linescount To 2 Step -1
        keyForeignID = Trim(CStr(wsArr(m, headers(4, 1))))
        allocationVal = Trim(CStr(wsArr(m, headers(6, 1))))
    
        'Add the dictionary key if seen for the first time
        If Not dictLinesLeft.Exists(keyForeignID) Then
            dictLinesLeft(keyForeignID) = 0
        End If
    
        'If Allocation is empty, count the line
        If Len(allocationVal) = 0 Then
            dictLinesLeft(keyForeignID) = dictLinesLeft(keyForeignID) + 1
        End If

    Next m

End If

'-----ALLOCATION LOOPS-----
m = 2
l = 9
k = 4
j = 4
flg = False
allocationlines = tobeallocated

For m = 2 To linescount
flg = False
If allocationlines = 0 Then Exit For

keyCountingID = Val(wsArr(m, headers(2, 1))) & "|" & Trim(CStr(wsArr(m, headers(3, 1))))
keyForeignID = Trim(CStr(wsArr(m, headers(4, 1)))) 'String key
i = 0

    If wsArr(m, headers(6, 1)) = "" Then
    If dictCountingRow.Exists(keyCountingID) Then
    j = dictCountingRow(keyCountingID)

        'Check if the ForeignID has been already allocated to a team member
        If headers(4, 1) > 0 Then
            If dictForeignID.Exists(keyForeignID) Then
                i = dictForeignID(keyForeignID)
                    If countingArr(2, i) > 0 Then
                                                    NamesArr(m, 1) = countingArr(3, i) 'write the owner name into the workload data
                                                    countingArr(2, i) = countingArr(2, i) - 1 'target to be allocated lowered after allocation
                                                    countingArr(j, i) = countingArr(j, i) + 1 'counting of allocated lines
                                                    flg = True
                                                    allocationlines = allocationlines - 1
                    End If
            End If
        End If
                
        If i = 0 Then
            If flg = False Then
                'primary and secondary owners
                For p = 1 To 2
                    
                    If headers(4, 1) > 0 Then
                    If flg = False Then
                    For l = 9 To teamscount + 7 'loop through the owners
                        If countingArr(2, l) > 0 Then
                        If dictLinesLeft.Exists(keyForeignID) Then
                        If countingArr(2, l) >= dictLinesLeft(keyForeignID) Then 'find the owner whose target is bigger than the ForeignID lines left
                            For k = 3 To categoriescount 'loop through the team matrix
                                If tsArr(k, l - 7) = p Then
                                    If wsArr(m, headers(3, 1)) = tsArr(k, 1) Then 'category
                                            If countingArr(j, l) <= countingArr(j, 7) Then 'if the number of already allocated lines is lower than the allocation per owner
                                                    NamesArr(m, 1) = countingArr(3, l) 'write the owner name into the workload data
                                                    countingArr(2, l) = countingArr(2, l) - 1 'target to be allocated lowered after allocation
                                                    countingArr(j, l) = countingArr(j, l) + 1 'counting of allocated lines
                                                    'add the ForeignID and the owner into dictForeignID
                                                    If headers(4, 1) > 0 Then
                                                        If Not dictForeignID.Exists(keyForeignID) Then
                                                            dictForeignID.Add keyForeignID, l
                                                        End If
                                                    End If
                                                    flg = True
                                                    allocationlines = allocationlines - 1
                                            End If
                                    End If
                                End If
                                If flg = True Then Exit For
                            Next k
                        End If
                        End If
                        End If
                        If flg = True Then Exit For
                    Next l
                    End If 'flg = False
                    End If 'headers(4, 1) > 0
                    If flg = True Then Exit For
                    
                    If flg = False Then
                    For l = 9 To teamscount + 7 'loop through the owners
                        If countingArr(2, l) > 0 Then
                            For k = 3 To categoriescount 'loop through the team matrix
                                If tsArr(k, l - 7) = p Then
                                    If wsArr(m, headers(3, 1)) = tsArr(k, 1) Then 'category
                                            If countingArr(j, l) <= countingArr(j, 7) Then 'if the number of already allocated lines is lower than the allocation per owner
                                                    NamesArr(m, 1) = countingArr(3, l) 'write the owner name into the workload data
                                                    countingArr(2, l) = countingArr(2, l) - 1 'target to be allocated lowered after allocation
                                                    countingArr(j, l) = countingArr(j, l) + 1 'counting of allocated lines
                                                    'add the ForeignID and the owner into dictForeignID
                                                    If headers(4, 1) > 0 Then
                                                        If Not dictForeignID.Exists(keyForeignID) Then
                                                            dictForeignID.Add keyForeignID, l
                                                        End If
                                                    End If
                                                    flg = True
                                                    allocationlines = allocationlines - 1
                                            End If
                                    End If
                                End If
                                If flg = True Then Exit For
                            Next k
                        End If
                        If flg = True Then Exit For
                    Next l
                    End If 'flg = False
                    If flg = True Then Exit For
                    
                Next p
            End If 'flg = False
        End If 'i=0
                   
    End If 'wsArr(m, columnscount + 1) <> ""
    End If 'wsArr(m, headers(6, 1)) = ""

Next m

ws.Range(ws.Cells(1, headers(6, 1)), ws.Cells(linescount, headers(6, 1))).Value2 = NamesArr
cs.Range(cs.Cells(1, 1), cs.Cells(countofprocesses, teamscount + 7)) = countingArr

'Clean supporting data
Set dictCountingRow = Nothing
Set dictForeignID = Nothing
Set dictLinesLeft = Nothing
Erase tsArr
Erase wsArr
Erase NamesArr
If Not cs Is Nothing Then
    cs.Delete
End If

'-----CREATE SUMMARIES-----

'Add dummy rows for unallocated lines below the Workload dataset
    totalUnallocated = 0
    For l = 1 To teamscount
        If Val(countingArr(2, l + 7)) > 0 Then
            totalUnallocated = totalUnallocated + Val(countingArr(2, l + 7))
        End If
    Next l

    Dim finalPivotLinesCount As Long
    finalPivotLinesCount = linescount

    If totalUnallocated > 0 Then
        Dim dummyArr() As Variant
        ReDim dummyArr(1 To totalUnallocated, 1 To columnscount)
        
        Dim dummyRow As Long
        dummyRow = 0
        
        Dim ownerTargetRemaining As Long, currentOwnerName As String
        
        For l = 1 To teamscount
            ownerTargetRemaining = Val(countingArr(2, l + 7))
            currentOwnerName = Trim(CStr(countingArr(3, l + 7)))
            
            If ownerTargetRemaining > 0 Then
                For p = 1 To ownerTargetRemaining
                    dummyRow = dummyRow + 1
                    dummyArr(dummyRow, headers(1, 1)) = "Unallocated"
                    dummyArr(dummyRow, headers(2, 1)) = "Unallocated lines"
                    dummyArr(dummyRow, headers(6, 1)) = currentOwnerName
                Next p
            End If
        Next l

        ws.Cells(linescount + 1, 1).Resize(totalUnallocated, columnscount).Value2 = dummyArr
        finalPivotLinesCount = linescount + totalUnallocated
        Erase dummyArr
    End If
    
Erase countingArr

 'If the Summary sheet exists, delete it and then add a new one
    On Error Resume Next
    Set summarySheet = wb.Sheets("Summary")
    On Error GoTo 0
    
    If Not summarySheet Is Nothing Then
        summarySheet.Delete
    End If
    
    Set summarySheet = ThisWorkbook.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    summarySheet.Name = "Summary"

'Get header names for pivot table field names
    Dim lineIDHeader As String, dateHeader As String, categoryHeader As String, allocHeader As String
    lineIDHeader = Trim(CStr(start.Range("C6").Value2))   ' LineID
    dateHeader = Trim(CStr(start.Range("C7").Value2))     ' Date
    categoryHeader = Trim(CStr(start.Range("C8").Value2)) ' Category
    allocHeader = Trim(CStr(start.Range("C11").Value2))   ' Allocation

    Dim pc As PivotCache, pt As PivotTable, sourceRange As Range
    
'Add a pivot table
    Set sourceRange = ws.Range(ws.Cells(1, 1), ws.Cells(finalPivotLinesCount, columnscount))
    
    Set pc = ThisWorkbook.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=sourceRange)
        
    Set pt = pc.CreatePivotTable( _
        TableDestination:=summarySheet.Range("A3"), _
        TableName:="SummaryPivot")
        
    pt.ManualUpdate = True
    
    'Add Category and Allocation as Rows
    With pt.PivotFields(categoryHeader)
        .Orientation = xlRowField
        .Position = 1
    End With
    
    With pt.PivotFields(allocHeader)
        .Orientation = xlRowField
        .Position = 2
    End With
    
    'Add Date as Columns
    With pt.PivotFields(dateHeader)
        .Orientation = xlColumnField
        .Position = 1
    End With
    
    'Add Count of LineID as Values
    With pt.PivotFields(lineIDHeader)
        .Orientation = xlDataField
        .Function = xlCount
        .Name = "Count of " & lineIDHeader
    End With
    
    pt.ManualUpdate = False
    
    'Format Summary sheet
    summarySheet.Activate
    summarySheet.Columns.AutoFit
    summarySheet.Range("A1").Select

MsgBox "Allocation completed successfully."

Application.ScreenUpdating = True
Application.DisplayAlerts = True

End Sub
