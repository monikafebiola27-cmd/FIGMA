Attribute VB_Name = "modFC_Config"
Option Explicit
' =====================================================================
' FOX_Check  |  modFC_Config
' Sheet names, CONFIG reading (by section marker and key, never by row
' position) and the shared lookups used by every other module.
' Runs on Excel for Windows and Excel for Mac: no Scripting runtime,
' no ADODB, no Declare statements anywhere in the project.
' Requires the class module clsDict (import clsDict.cls).
' =====================================================================

Public Const SH_CONTROL As String = "CONTROL"
Public Const SH_CONFIG As String = "CONFIG"
Public Const SH_J2RAW As String = "J2_RAW"
Public Const SH_J2CHECKS As String = "J2_CHECKS"
Public Const SH_CARD As String = "INPUT_CARD"
Public Const SH_FOXRAW As String = "FOX_RAW"
Public Const SH_REVAL As String = "REVAL"
Public Const SH_LOG As String = "LOG"
Public Const SH_BLOTTER As String = "BLOTTER"

Public Const HDR_ROW As Long = 4            ' header row of every output sheet; data starts at HDR_ROW + 1
Public Const CHECKS_TABLE_HDR As Long = 16  ' header row of the flagged-rows table on J2_CHECKS

Public Const ERR_BASE As Long = vbObjectError + 1000

' Loaded by LoadConfig, used everywhere
Public gCfg As clsDict          ' key -> value as text
Public gCfgRaw As clsDict       ' key -> raw cell value (Variant)
Public gJ2Hdr As clsDict        ' field -> header text (upper case)
Public gJ2Req As clsDict        ' field -> Boolean
Public gFoxHdr As clsDict
Public gFoxReq As clsDict
Public gDir As clsDict          ' action type -> Variant(0..5): bank action, ccy1, ccy2, side, customer buys, margin sign
Public gDirOrder As clsDict     ' action type -> position in the [DIRECTIONS] table (for sorting)
Public gMargin As clsDict       ' fcy -> Variant(0..1): margin, rate decimals
Public gHol As clsDict          ' date serial (as text) -> True
Public gStatic As Variant       ' 2D array (1..n, 1..2): FOX field, value to type; Empty when there is none
Public gStaticCount As Long

' ---------------------------------------------------------------------
' Dictionary that runs on Windows and Mac Excel (clsDict class module; keys are case-insensitive).
Public Function NewDict() As clsDict
    Set NewDict = New clsDict
End Function

' Returns the worksheet or raises a clear error (no Subscript out of range).
Public Function GetSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    Dim i As Long
    For i = 1 To ThisWorkbook.Worksheets.Count
        If StrComp(Trim$(ThisWorkbook.Worksheets(i).Name), Trim$(sheetName), vbTextCompare) = 0 Then
            Set ws = ThisWorkbook.Worksheets(i)
            Exit For
        End If
    Next i
    If ws Is Nothing Then
        Err.Raise ERR_BASE + 1, "GetSheet", "Sheet '" & sheetName & "' was not found in " & ThisWorkbook.Name & ". Do not rename the sheets."
    End If
    Set GetSheet = ws
End Function

' True when this workbook has a sheet with the name (never raises).
Public Function SheetExists(ByVal sheetName As String) As Boolean
    Dim i As Long
    For i = 1 To ThisWorkbook.Worksheets.Count
        If StrComp(Trim$(ThisWorkbook.Worksheets(i).Name), Trim$(sheetName), vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next i
End Function

' Safe text of a cell: blank for empty cells, error values and multi-cell ranges.
Public Function CellText(ByVal c As Range) As String
    Dim v As Variant
    If c Is Nothing Then Exit Function
    v = c.Value
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    CellText = Trim$(CStr(v))
End Function

' Safe raw value of a cell: Empty for error values and multi-cell ranges.
Public Function CellRaw(ByVal c As Range) As Variant
    Dim v As Variant
    If c Is Nothing Then Exit Function
    v = c.Value
    If IsError(v) Then Exit Function
    If IsArray(v) Then Exit Function
    CellRaw = v
End Function

' Last populated row of a column that is always filled (never a column with gaps).
Public Function LastRowIn(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRowIn = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' True when the file exists. Works with Windows paths and Mac POSIX paths; never raises.
Public Function FileExists(ByVal path As String) As Boolean
    Dim attr As Long
    If Len(Trim$(path)) = 0 Then Exit Function
    On Error Resume Next
    attr = GetAttr(path)
    If Err.Number = 0 Then
        FileExists = ((attr And vbDirectory) = 0)
    Else
        Err.Clear
        FileExists = (Len(Dir$(path)) > 0)
        If Err.Number <> 0 Then
            Err.Clear
            FileExists = False
        End If
    End If
    On Error GoTo 0
End Function

' Excel for Mac is sandboxed: a file the user picked in a dialog is readable, a typed path may not be.
' Asking for access once makes Open / Workbooks.Open work for typed paths too. Does nothing on Windows.
Public Sub GrantMacAccess(ByVal path As String)
    #If Mac Then
        On Error Resume Next
        Application.GrantAccessToMultipleFiles Array(path)
        On Error GoTo 0
    #End If
End Sub

' ---------------------------------------------------------------------
Private Function FindSectionRow(ByVal ws As Worksheet, ByVal marker As String) As Long
    Dim lastRow As Long
    Dim r As Long
    lastRow = LastRowIn(ws, 1)   ' column A of CONFIG ends with the "End of CONFIG" line, so it is reliably populated
    For r = 1 To lastRow
        If StrComp(CellText(ws.Cells(r, 1)), marker, vbTextCompare) = 0 Then
            FindSectionRow = r
            Exit Function
        End If
    Next r
    Err.Raise ERR_BASE + 2, "FindSectionRow", "Section " & marker & " was not found on CONFIG (column A)."
End Function

' First and last data row of a section: marker row + 2 down to the first blank cell in column A.
Private Sub SectionBounds(ByVal ws As Worksheet, ByVal marker As String, ByRef firstRow As Long, ByRef lastRow As Long)
    Dim r As Long
    r = FindSectionRow(ws, marker)
    firstRow = r + 2
    lastRow = firstRow - 1
    r = firstRow
    Do While r <= ws.Rows.Count
        If Len(CellText(ws.Cells(r, 1))) = 0 Then Exit Do
        lastRow = r
        r = r + 1
    Loop
End Sub

' ---------------------------------------------------------------------
Public Sub LoadConfig()
    Dim ws As Worksheet
    Dim f As Long, l As Long, r As Long, i As Long
    Dim k As String
    Dim hv As Variant
    Dim hd As Date

    Set ws = GetSheet(SH_CONFIG)

    ' [SETTINGS]
    Set gCfg = NewDict()
    Set gCfgRaw = NewDict()
    SectionBounds ws, "[SETTINGS]", f, l
    For r = f To l
        k = CellText(ws.Cells(r, 1))
        gCfg.Item(k) = CellText(ws.Cells(r, 2))        ' assignment, so a repeated key never raises
        gCfgRaw.Item(k) = CellRaw(ws.Cells(r, 2))
    Next r

    ' [J2_HEADERS]
    Set gJ2Hdr = NewDict()
    Set gJ2Req = NewDict()
    SectionBounds ws, "[J2_HEADERS]", f, l
    For r = f To l
        k = CellText(ws.Cells(r, 1))
        gJ2Hdr.Item(k) = UCase$(CellText(ws.Cells(r, 2)))
        gJ2Req.Item(k) = (UCase$(CellText(ws.Cells(r, 3))) = "Y")
    Next r

    ' [FOX_HEADERS]
    Set gFoxHdr = NewDict()
    Set gFoxReq = NewDict()
    SectionBounds ws, "[FOX_HEADERS]", f, l
    For r = f To l
        k = CellText(ws.Cells(r, 1))
        gFoxHdr.Item(k) = UCase$(CellText(ws.Cells(r, 2)))
        gFoxReq.Item(k) = (UCase$(CellText(ws.Cells(r, 3))) = "Y")
    Next r

    ' [DIRECTIONS]
    Set gDir = NewDict()
    Set gDirOrder = NewDict()
    SectionBounds ws, "[DIRECTIONS]", f, l
    i = 0
    For r = f To l
        k = UCase$(CellText(ws.Cells(r, 1)))
        gDir.Item(k) = Array(CellText(ws.Cells(r, 2)), UCase$(CellText(ws.Cells(r, 3))), UCase$(CellText(ws.Cells(r, 4))), _
                             UCase$(CellText(ws.Cells(r, 5))), UCase$(CellText(ws.Cells(r, 6))), NumOrDefault(CellRaw(ws.Cells(r, 7)), -1))
        i = i + 1
        gDirOrder.Item(k) = i
    Next r
    If gDir.Count = 0 Then Err.Raise ERR_BASE + 3, "LoadConfig", "[DIRECTIONS] on CONFIG is empty."

    ' [MARGINS]
    Set gMargin = NewDict()
    SectionBounds ws, "[MARGINS]", f, l
    For r = f To l
        k = UCase$(CellText(ws.Cells(r, 1)))
        gMargin.Item(k) = Array(NumOrDefault(CellRaw(ws.Cells(r, 2)), 0), NumOrDefault(CellRaw(ws.Cells(r, 3)), 0))
    Next r
    If Not gMargin.Exists("*") Then gMargin.Item("*") = Array(0#, 0#)

    ' [HOLIDAYS]
    Set gHol = NewDict()
    SectionBounds ws, "[HOLIDAYS]", f, l
    For r = f To l
        hv = CellRaw(ws.Cells(r, 1))
        If TryParseDateAny(hv, "DMY", hd) Then gHol.Item(CStr(CLng(Int(CDbl(hd))))) = True
    Next r

    ' [FOX_STATIC]
    SectionBounds ws, "[FOX_STATIC]", f, l
    gStaticCount = l - f + 1
    If gStaticCount < 1 Then gStaticCount = 0
    If gStaticCount > 0 Then
        ReDim gStatic(1 To gStaticCount, 1 To 2)
        For r = f To l
            gStatic(r - f + 1, 1) = CellText(ws.Cells(r, 1))
            gStatic(r - f + 1, 2) = CellText(ws.Cells(r, 2))
        Next r
    Else
        gStatic = Empty
    End If
End Sub

' True when the setting exists in [SETTINGS] with a non-blank value.
Public Function CfgHas(ByVal key As String) As Boolean
    If gCfg Is Nothing Then LoadConfig
    If Not gCfg.Exists(key) Then Exit Function
    CfgHas = (Len(CStr(gCfg.Item(key))) > 0)
End Function

' Text value of a setting; raises if the key is missing.
Public Function Cfg(ByVal key As String) As String
    If gCfg Is Nothing Then LoadConfig
    If Not gCfg.Exists(key) Then Err.Raise ERR_BASE + 4, "Cfg", "Setting '" & key & "' is missing from [SETTINGS] on CONFIG."
    Cfg = CStr(gCfg.Item(key))
End Function

' Text value of a setting with a default when the key is absent or blank.
Public Function CfgOr(ByVal key As String, ByVal dflt As String) As String
    If gCfg Is Nothing Then LoadConfig
    If gCfg.Exists(key) Then
        CfgOr = CStr(gCfg.Item(key))
        If Len(CfgOr) = 0 Then CfgOr = dflt
    Else
        CfgOr = dflt
    End If
End Function

' Numeric value of a setting (accepts a number typed in the cell or numeric text).
' A blank cell counts as 0 (as before); any other non-numeric content raises.
Public Function CfgNum(ByVal key As String) As Double
    Dim v As Variant
    Dim d As Double
    If gCfgRaw Is Nothing Then LoadConfig
    If Not gCfgRaw.Exists(key) Then Err.Raise ERR_BASE + 4, "CfgNum", "Setting '" & key & "' is missing from [SETTINGS] on CONFIG."
    v = gCfgRaw.Item(key)
    If IsEmpty(v) Then
        CfgNum = 0
    ElseIf VarType(v) = vbString And Len(Trim$(CStr(v))) = 0 Then
        CfgNum = 0
    ElseIf TryNumFromVariant(v, d) Then
        CfgNum = d
    Else
        Err.Raise ERR_BASE + 5, "CfgNum", "Setting '" & key & "' must be a number (found '" & CStr(v) & "')."
    End If
End Function

' Numeric setting with a default when the key is absent or blank (for settings added after a workbook was first set up).
' A value that is present but not a number raises, so a typo never silently becomes the default.
Public Function CfgNumOr(ByVal key As String, ByVal dflt As Double) As Double
    Dim v As Variant
    Dim d As Double
    If gCfgRaw Is Nothing Then LoadConfig
    CfgNumOr = dflt
    If Not gCfgRaw.Exists(key) Then Exit Function
    v = gCfgRaw.Item(key)
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(CStr(v))) = 0 Then Exit Function
    End If
    If TryNumFromVariant(v, d) Then
        CfgNumOr = d
    Else
        Err.Raise ERR_BASE + 5, "CfgNumOr", "Setting '" & key & "' must be a number (found '" & CStr(v) & "')."
    End If
End Function

' Time-of-day setting as a fraction of a day (accepts an Excel time or text such as 15:00).
Public Function CfgTime(ByVal key As String) As Double
    Dim v As Variant
    Dim hh As Long, mi As Long, ss As Long
    If gCfgRaw Is Nothing Then LoadConfig
    If Not gCfgRaw.Exists(key) Then Err.Raise ERR_BASE + 4, "CfgTime", "Setting '" & key & "' is missing from [SETTINGS] on CONFIG."
    v = gCfgRaw.Item(key)
    If VarType(v) = vbDate Then
        CfgTime = CDbl(v) - Int(CDbl(v))
    ElseIf VarType(v) = vbDouble Or VarType(v) = vbSingle Or VarType(v) = vbCurrency Or VarType(v) = vbDecimal Then
        CfgTime = CDbl(v) - Int(CDbl(v))
    ElseIf TryParseTimeText(CStr(v), hh, mi, ss) Then
        CfgTime = CDbl(TimeSerial(hh, mi, ss))
    Else
        Err.Raise ERR_BASE + 6, "CfgTime", "Setting '" & key & "' must be a time such as 15:00 (found '" & CStr(v) & "')."
    End If
End Function

Private Function NumOrDefault(ByVal v As Variant, ByVal dflt As Double) As Double
    Dim d As Double
    NumOrDefault = dflt
    If IsEmpty(v) Then Exit Function
    If IsError(v) Then Exit Function
    If TryNumFromVariant(v, d) Then
        NumOrDefault = d
    ElseIf IsNumeric(v) Then
        NumOrDefault = CDbl(v)
    End If
End Function

' Margin and rate decimals for a currency ("*" row is the default).
Public Sub MarginFor(ByVal fcy As String, ByRef margin As Double, ByRef decimals As Long)
    Dim a As Variant
    If gMargin Is Nothing Then LoadConfig
    If gMargin.Exists(UCase$(Trim$(fcy))) Then
        a = gMargin.Item(UCase$(Trim$(fcy)))
    Else
        a = gMargin.Item("*")
    End If
    margin = CDbl(a(0))
    decimals = CLng(a(1))
End Sub

Public Function IsBusinessDay(ByVal d As Date) As Boolean
    If gHol Is Nothing Then LoadConfig
    If Weekday(d, vbMonday) > 5 Then Exit Function
    If gHol.Exists(CStr(CLng(Int(CDbl(d))))) Then Exit Function
    IsBusinessDay = True
End Function

' Booking date rule: at or after the cut-off books on the next day; then roll to a business day.
Public Function BookingDateOf(ByVal ts As Date) As Date
    Dim d As Date
    Dim frac As Double
    Dim cutoff As Double
    Dim guard As Long
    cutoff = CfgTime("CutoffTime")
    d = CDate(Int(CDbl(ts)))
    frac = CDbl(ts) - CDbl(d)
    If frac >= cutoff - 0.0000005 Then d = d + 1
    guard = 0
    Do While Not IsBusinessDay(d)
        d = d + 1
        guard = guard + 1
        If guard > 3660 Then Err.Raise ERR_BASE + 7, "BookingDateOf", "No business day found within ten years of " & Format$(ts, "yyyy-mm-dd") & ". Check [HOLIDAYS] on CONFIG."
    Loop
    BookingDateOf = d
End Function
