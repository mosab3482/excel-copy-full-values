Attribute VB_Name = "FullValueCopy"
' =====================================================================
' Copy full values  -  Ctrl+Shift+C
' https://github.com/mosab3482/excel-copy-full-values   (MIT License)
'
' Excel's own Ctrl+C copies numbers the way they are SHOWN: a cell that holds 2.46044164037855 but is
' formatted with two decimals is copied as "2.46". Web pages, other programs and most databases can
' only read that shown text, so the hidden digits are lost.
'
' This macro copies the selected cells with the value they really HOLD (15 significant digits, the
' same as in the formula bar) as plain tab-separated text, so any paste gets the exact figures.
'
'   - Select a block of cells, press Ctrl+Shift+C, then paste anywhere with Ctrl+V.
'   - Numbers are written in plain notation with a "." decimal point, whatever the Windows language
'     (never 1E-07, never a thousands separator).
'   - Text cells are copied as they are; error cells (#N/A, #DIV/0!) as shown; empty cells stay empty.
'   - Hidden rows and columns (also rows hidden by a filter) are left out, as on screen.
'   - Whole selected columns or rows stop at the last used cell.
'   - One block at a time: a selection made of several separate blocks is refused.
'
' Install it once in the Personal Macro Workbook so it works in every workbook (see the README).
' Needs Excel 2010 or newer for Windows (32-bit or 64-bit). Reads nothing but the selection, writes
' nothing but the clipboard, never touches a file or the network.
' =====================================================================

Option Explicit

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal src As LongPtr, ByVal length As LongPtr)

Private Const TITLE As String = "Copy full values"

Public Sub CopyFullValues()
Attribute CopyFullValues.VB_ProcData.VB_Invoke_Func = "C\n14"
    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the cells to copy first.", vbInformation, TITLE
        Exit Sub
    End If
    If Selection.Areas.Count > 1 Then
        MsgBox "Select one block of cells (not several separate blocks).", vbInformation, TITLE
        Exit Sub
    End If

    Dim ws As Worksheet, area As Range, used As Range
    Set area = Selection.Areas(1)
    Set ws = area.Worksheet
    Set used = ws.UsedRange

    ' Whole columns / rows selected: stop at the last used row and column instead of a million empty lines.
    Dim lastRow As Long, lastCol As Long
    lastRow = Application.WorksheetFunction.Min(area.Row + area.Rows.Count - 1, used.Row + used.Rows.Count - 1)
    lastCol = Application.WorksheetFunction.Min(area.Column + area.Columns.Count - 1, used.Column + used.Columns.Count - 1)
    If lastRow < area.Row Or lastCol < area.Column Then
        MsgBox "The selected cells are empty.", vbInformation, TITLE
        Exit Sub
    End If
    Set area = ws.Range(area.Cells(1, 1), ws.Cells(lastRow, lastCol))

    Dim nRows As Long, nCols As Long, values As Variant
    nRows = area.Rows.Count
    nCols = area.Columns.Count
    If nRows = 1 And nCols = 1 Then
        ReDim values(1 To 1, 1 To 1)
        values(1, 1) = area.Value2
    Else
        values = area.Value2
    End If

    Dim lines() As String, parts() As String
    Dim r As Long, c As Long, lineCount As Long, cellCount As Long, copied As Long
    ReDim lines(0 To nRows - 1)
    ReDim parts(0 To nCols - 1)
    For r = 1 To nRows
        If Not area.Rows(r).EntireRow.Hidden Then
            cellCount = 0
            For c = 1 To nCols
                If Not area.Columns(c).EntireColumn.Hidden Then
                    parts(cellCount) = CellText(values(r, c), area.Cells(r, c))
                    cellCount = cellCount + 1
                    copied = copied + 1
                End If
            Next c
            If cellCount > 0 Then
                ReDim Preserve parts(0 To cellCount - 1)
                lines(lineCount) = Join(parts, vbTab)
                ReDim parts(0 To nCols - 1)
                lineCount = lineCount + 1
            End If
        End If
    Next r
    If lineCount = 0 Then
        MsgBox "Every selected row or column is hidden: nothing to copy.", vbInformation, TITLE
        Exit Sub
    End If
    ReDim Preserve lines(0 To lineCount - 1)

    Application.CutCopyMode = False
    If Not SetClipboardText(Join(lines, vbCrLf) & vbCrLf) Then
        MsgBox "The clipboard is busy. Try again.", vbExclamation, TITLE
        Exit Sub
    End If
    Application.StatusBar = "Copied " & copied & " cell" & IIf(copied = 1, "", "s") & " with full values. Paste with Ctrl+V."
    Application.OnTime Now + TimeSerial(0, 0, 4), "'" & ThisWorkbook.Name & "'!FullValueCopy.ResetStatusBar"
End Sub

' Runs by itself each time Excel starts (from the Personal Macro Workbook). The shortcut stored with the
' macro is the LETTER C, which an Arabic, Russian, Greek... keyboard does not type; this also binds the
' physical C key (key code 67), so Ctrl+Shift+C works whatever the keyboard language is.
Public Sub Auto_Open()
    Application.OnKey "^+{67}", "'" & ThisWorkbook.Name & "'!FullValueCopy.CopyFullValues"
End Sub

Public Sub ResetStatusBar()
    Application.StatusBar = False
End Sub

' One cell as text: a number with every digit Excel keeps, anything else as it is.
Private Function CellText(ByVal v As Variant, ByVal cell As Range) As String
    Select Case VarType(v)
        Case vbEmpty
            CellText = ""
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong, vbByte
            CellText = PlainNumber(CDbl(v))
        Case vbError
            CellText = cell.Text
        Case vbBoolean
            CellText = IIf(v, "TRUE", "FALSE")
        Case Else
            CellText = QuoteIfNeeded(CStr(v))
    End Select
End Function

' A number in plain decimal notation with "." as the decimal point: 2.46044164037855, 0.0000001, -0.5, 150000000000000000000.
' Str$ always uses "." (whatever the Windows language) and keeps 15 significant digits, like Excel; its exponent is written out.
Private Function PlainNumber(ByVal d As Double) As String
    Dim s As String, mantissa As String, digits As String, wholePart As String, fraction As String
    Dim negative As Boolean, p As Long, exponent As Long, pointPos As Long

    s = Trim$(Str$(d))
    If Left$(s, 1) = "-" Then
        negative = True
        s = Mid$(s, 2)
    End If
    p = InStr(1, s, "E", vbTextCompare)
    If p > 0 Then
        exponent = CLng(Mid$(s, p + 1))
        mantissa = Left$(s, p - 1)
    Else
        mantissa = s
    End If
    p = InStr(1, mantissa, ".")
    If p > 0 Then
        digits = Left$(mantissa, p - 1) & Mid$(mantissa, p + 1)
        pointPos = p - 1
    Else
        digits = mantissa
        pointPos = Len(mantissa)
    End If
    pointPos = pointPos + exponent
    If pointPos <= 0 Then
        digits = String$(1 - pointPos, "0") & digits
        pointPos = 1
    ElseIf pointPos > Len(digits) Then
        digits = digits & String$(pointPos - Len(digits), "0")
    End If

    wholePart = Left$(digits, pointPos)
    fraction = Mid$(digits, pointPos + 1)
    Do While Len(wholePart) > 1 And Left$(wholePart, 1) = "0"
        wholePart = Mid$(wholePart, 2)
    Loop
    Do While Len(fraction) > 0 And Right$(fraction, 1) = "0"
        fraction = Left$(fraction, Len(fraction) - 1)
    Loop
    If wholePart = "" Then wholePart = "0"

    s = wholePart
    If Len(fraction) > 0 Then s = s & "." & fraction
    If negative And s <> "0" Then s = "-" & s
    PlainNumber = s
End Function

' Text holding a tab, a line break or a quote is wrapped in quotes, as Excel itself does, so it stays one cell.
Private Function QuoteIfNeeded(ByVal s As String) As String
    If InStr(s, vbTab) > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Or InStr(s, """") > 0 Then
        QuoteIfNeeded = """" & Replace(s, """", """""") & """"
    Else
        QuoteIfNeeded = s
    End If
End Function

' Puts Unicode text on the Windows clipboard (as Ctrl+C does for text).
Private Function SetClipboardText(ByVal text As String) As Boolean
    Const GMEM_MOVEABLE As Long = &H2
    Const CF_UNICODETEXT As Long = 13
    Dim bytes As LongPtr, hMem As LongPtr, ptr As LongPtr

    bytes = (Len(text) + 1) * 2 ' the text and its closing null character
    hMem = GlobalAlloc(GMEM_MOVEABLE, bytes)
    If hMem = 0 Then Exit Function
    ptr = GlobalLock(hMem)
    If ptr = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    CopyMemory ptr, StrPtr(text), bytes
    GlobalUnlock hMem

    If OpenClipboard(0) = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(CF_UNICODETEXT, hMem) = 0 Then
        CloseClipboard
        GlobalFree hMem
        Exit Function
    End If
    CloseClipboard ' the clipboard owns the memory now
    SetClipboardText = True
End Function
