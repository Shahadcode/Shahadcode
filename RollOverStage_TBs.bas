'===============================================================================
' Module:  RollOverStage_TBs
' Purpose: Automates the Roll Over Stage process for the TBs sheet.
'          - Inserts a new column after F, copies values/formulas as specified.
'          - Inserts a column before the Current Month column (referenced by BT3),
'            copies values/formulas into the new column.
'          - Inserts a column before the Current Month USD column (referenced by CW3),
'            copies the previous column's formulas into the new column.
'===============================================================================
Option Explicit

Public Sub RollOverStage_TBs()

    Dim ws As Worksheet
    Dim currentMonthCol As Long
    Dim currentMonthUSDCol As Long
    Dim newCol As Long
    Dim lastRow As Long
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    On Error GoTo ErrHandler
    
    Set ws = ThisWorkbook.Sheets("TBs")
    
    '===========================================================================
    ' PART 1: Insert new column after Column F
    '===========================================================================
    
    ' Insert a new column after F (i.e., insert at column G)
    ws.Columns("G").Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    
    ' Copy F6 and Paste VALUES in G6
    ws.Range("F6").Copy
    ws.Range("G6").PasteSpecial Paste:=xlPasteValues
    
    ' Copy F7:F32 and paste FORMULAS in G7:G32
    ws.Range("F7:F32").Copy
    ws.Range("G7:G32").PasteSpecial Paste:=xlPasteFormulas
    
    ' Copy F39 and Paste VALUES in G39
    ws.Range("F39").Copy
    ws.Range("G39").PasteSpecial Paste:=xlPasteValues
    
    ' Copy F40:F62 and paste FORMULAS in G40:G62
    ws.Range("F40:F62").Copy
    ws.Range("G40:G62").PasteSpecial Paste:=xlPasteFormulas
    
    ' Copy F68 and Paste VALUES in G68
    ws.Range("F68").Copy
    ws.Range("G68").PasteSpecial Paste:=xlPasteValues
    
    ' Copy F71:F600 and Paste VALUES in G71:G600
    ws.Range("F71:F600").Copy
    ws.Range("G71:G600").PasteSpecial Paste:=xlPasteValues
    
    Application.CutCopyMode = False
    
    '===========================================================================
    ' PART 2: Insert column before Current Month column (referenced by BT3)
    '         NOTE: After inserting column G in Part 1, all columns shifted right
    '         by 1. The original BT3 reference is now at column BU3.
    '         We dynamically find the Current Month column by searching for the
    '         header value that was in BT3 before the shift (now BU3).
    '===========================================================================
    
    ' After Part 1 insert, original column BT (col 72) is now column BU (col 73).
    ' The "Current Month" indicator cell that was BT3 is now at BU3.
    ' We need to insert before BU (the current month column), making the new
    ' column BT, and BU stays as the current month column.
    
    currentMonthCol = 73  ' Column BU (was BT before Part 1 insert)
    
    ' Insert column before the Current Month column
    ' This inserts a new column at position 73, pushing Current Month to col 74
    ws.Columns(currentMonthCol).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    
    ' Now: New empty column = col 73 (BU), Current Month column = col 74 (BV)
    newCol = currentMonthCol        ' The newly inserted column (BU)
    currentMonthCol = currentMonthCol + 1  ' Current Month shifted to BV (col 74)
    
    ' Copy Current Month cell row 6 and Paste VALUES in new column row 6
    ws.Cells(6, currentMonthCol).Copy
    ws.Cells(6, newCol).PasteSpecial Paste:=xlPasteValues
    
    ' Copy Current Month cell row 39 and Paste VALUES in new column row 39
    ws.Cells(39, currentMonthCol).Copy
    ws.Cells(39, newCol).PasteSpecial Paste:=xlPasteValues
    
    ' Copy Current Month cell row 68 and Paste VALUES in new column row 68
    ws.Cells(68, currentMonthCol).Copy
    ws.Cells(68, newCol).PasteSpecial Paste:=xlPasteValues
    
    ' Copy Current Month rows 7:34 and paste FORMULAS in new column rows 7:34
    ws.Range(ws.Cells(7, currentMonthCol), ws.Cells(34, currentMonthCol)).Copy
    ws.Range(ws.Cells(7, newCol), ws.Cells(34, newCol)).PasteSpecial Paste:=xlPasteFormulas
    
    ' Copy Current Month rows 40:60 and paste FORMULAS in new column rows 40:60
    ws.Range(ws.Cells(40, currentMonthCol), ws.Cells(60, currentMonthCol)).Copy
    ws.Range(ws.Cells(40, newCol), ws.Cells(60, newCol)).PasteSpecial Paste:=xlPasteFormulas
    
    ' Copy Current Month rows 71:600 and paste VALUES in new column rows 71:600
    ws.Range(ws.Cells(71, currentMonthCol), ws.Cells(600, currentMonthCol)).Copy
    ws.Range(ws.Cells(71, newCol), ws.Cells(600, newCol)).PasteSpecial Paste:=xlPasteValues
    
    Application.CutCopyMode = False
    
    '===========================================================================
    ' PART 3: Insert column before Current Month USD column (referenced by CW3)
    '         NOTE: After Parts 1 & 2, original CW (col 101) shifted right by 2
    '         to column CY (col 103). We insert before it and copy the entire
    '         previous column's formulas into the new column.
    '===========================================================================
    
    ' Original CW was col 101. After 2 inserts (Part 1 + Part 2), it is now col 103.
    currentMonthUSDCol = 103  ' Current Month USD column (was CW, now CY after shifts)
    
    ' Insert column before Current Month USD column
    ws.Columns(currentMonthUSDCol).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    
    ' Now: New empty column = col 103, Current Month USD = col 104
    ' The previous column (the one before the new insert) = col 102
    ' Copy the ENTIRE previous column (col 102) and paste FORMULAS into new column (col 103)
    newCol = currentMonthUSDCol          ' The newly inserted column (col 103)
    Dim prevCol As Long
    prevCol = currentMonthUSDCol - 1     ' Previous column (col 102)
    
    ' Determine the used range to avoid copying the entire column
    lastRow = ws.Cells(ws.Rows.Count, prevCol).End(xlUp).Row
    If lastRow < 600 Then lastRow = 600  ' Ensure at least row 600 is covered
    
    ' Copy previous column and paste formulas into new column
    ws.Range(ws.Cells(1, prevCol), ws.Cells(lastRow, prevCol)).Copy
    ws.Range(ws.Cells(1, newCol), ws.Cells(lastRow, newCol)).PasteSpecial Paste:=xlPasteFormulas
    
    ' Also copy formatting from previous column
    ws.Range(ws.Cells(1, prevCol), ws.Cells(lastRow, prevCol)).Copy
    ws.Range(ws.Cells(1, newCol), ws.Cells(lastRow, newCol)).PasteSpecial Paste:=xlPasteFormats
    
    Application.CutCopyMode = False
    
    '===========================================================================
    ' CLEANUP
    '===========================================================================
    
    ws.Range("A1").Select
    
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    
    MsgBox "Roll Over Stage (TBs) completed successfully!", vbInformation, "Roll Over"
    Exit Sub

ErrHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "An error occurred during Roll Over:" & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Roll Over Error"
           
End Sub
