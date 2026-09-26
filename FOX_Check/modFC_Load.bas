Attribute VB_Name = "modFC_Load"
Option Explicit
' =====================================================================
' FOX_Check  |  modFC_Load
' Loads the J2 Admin CSV into J2_RAW (+ J2_CHECKS), aggregates J2_RAW
' into expected deals, and loads the FOX download into FOX_RAW.
' Columns are found by header name, never by position.
' =====================================================================

' J2_RAW columns
Public Const J_ROW As Long = 1
Public Const J_TS As Long = 2
Public Const J_DATE As Long = 3
Public Const J_TIME As Long = 4
Public Const J_BOOK As Long = 5
Public Const J_ACTION As Long = 6
Public Const J_FCY As Long = 7
Public Const J_IDR As Long = 8
Public Const J_FCYAMT As Long = 9
Public Const J_SRCCCY As Long = 10
Public Const J_SRCAMT As Long = 11
Public Const J_TGTCCY As Long = 12
Public Const J_TGTAMT As Long = 13
Public Const J_RATE As Long = 14
Public Const J_SRCACCT As Long = 15
Public Const J_TGTACCT As Long = 16
Public Const J_CHANNEL As Long = 17
Public Const J_FLAGS As Long = 18
Public Const J_INCL As Long = 19
Public Const J_COLS As Long = 19

' Deal (expected) columns
Public Const D_KEY As Long = 1
Public Const D_DATE As Long = 2
Public Const D_FCY As Long = 3
Public Const D_ACTION As Long = 4
Public Const D_ROWS As Long = 5
Public Const D_IDR As Long = 6
Public Const D_FCYAMT As Long = 7
Public Const D_CARD As Long = 8
Public Const D_FIRST As Long = 9
Public Const D_LAST As Long = 10
Public Const D_MARGIN As Long = 11
Public Const D_DEC As Long = 12
Public Const D_WRATE As Long = 13
Public Const D_APPRATE As Long = 14
Public Const D_BASE As Long = 15
Public Const D_CCY1 As Long = 16
Public Const D_CCY2 As Long = 17
Public Const D_SIDE As Long = 18
Public Const D_CUSTBUYS As Long = 19
Public Const D_IMPLIED As Long = 20
Public Const D_MARGINIDR As Long = 21
Public Const D_TYPED As Long = 22
Public Const D_BANKACTION As Long = 23
Public Const D_COLS As Long = 23

' FOX_RAW columns (1..17 are written to the sheet; 18..19 are working columns)
Public Const F_ROW As Long = 1
Public Const F_CONTNO As Long = 2
Public Const F_PKG As Long = 3
Public Const F_PARTYNAME As Long = 4
Public Const F_PARTY As Long = 5
Public Const F_CONTENT As Long = 6
Public Const F_BOOK As Long = 7
Public Const F_VAL As Long = 8
Public Const F_FCY As Long = 9
Public Const F_IDR As Long = 10
Public Const F_FCYAMT As Long = 11
Public Const F_RATE As Long = 12
Public Const F_DIR As Long = 13
Public Const F_ST As Long = 14
Public Const F_ISCPTY As Long = 15
Public Const F_INDATES As Long = 16
Public Const F_FLAGS As Long = 17
Public Const F_FCYSIGNED As Long = 18
Public Const F_IDRSIGNED As Long = 19
Public Const F_COLS As Long = 19
Public Const F_SHEETCOLS As Long = 17

' ---------------------------------------------------------------------
' Loads the J2 CSV. Returns the number of data rows written to J2_RAW.
' ---------------------------------------------------------------------
Public Function LoadJ2(ByVal path As String) As Long
    Dim ws As Worksheet
    Dim txt As String, delim As String, h As String, flags As String, tsText As String
    Dim lines As Variant, hdr As Variant, fields As Variant, fld As Variant
    Dim colIdx As clsDict, fieldCol As clsDict, seen As clsDict
    Dim i As Long, j As Long, hi As Long, n As Long, nLines As Long
    Dim out As Variant
    Dim ts As Date, bd As Date
    Dim srcAmt As Double, tgtAmt As Double, idrAmt As Double, fcyAmt As Double
    Dim srcCcy As String, tgtCcy As String, action As String, fcy As String, dupKey As String
    Dim okTs As Boolean, okSrc As Boolean, okTgt As Boolean, included As Boolean, inHours As Boolean
    Dim localCcy As String, cutoff As Double, mopen As Double, frac As Double
    Dim excludeInHours As Boolean, hasOpen As Boolean

    Set ws = GetSheet(SH_J2RAW)
    localCcy = UCase$(Cfg("LocalCurrency"))
    cutoff = CfgTime("CutoffTime")
    hasOpen = CfgHas("MarketOpenTime")
    mopen = 0
    If hasOpen Then mopen = CfgTime("MarketOpenTime")
    excludeInHours = (UCase$(CfgOr("ExcludeInHours", "N")) = "Y")
    delim = CfgOr("CsvDelimiter", ",")
    If UCase$(delim) = "TAB" Then delim = vbTab
    If Len(delim) = 0 Then delim = ","

    txt = ReadTextFile(path)
    lines = SplitLines(txt)
    txt = ""
    nLines = UBound(lines) - LBound(lines) + 1
    If nLines < 2 Then Err.Raise ERR_BASE + 10, "LoadJ2", "The J2 file has no data rows: " & path

    ' header = first non-blank line
    hi = -1
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            hi = i
            Exit For
        End If
    Next i
    If hi < 0 Then Err.Raise ERR_BASE + 10, "LoadJ2", "The J2 file is empty: " & path
    hdr = ParseCsvLine(CStr(lines(hi)), delim)
    Set colIdx = NewDict()
    For j = LBound(hdr) To UBound(hdr)
        h = UCase$(Trim$(CStr(hdr(j))))
        If Len(h) > 0 Then
            If Not colIdx.Exists(h) Then colIdx.Item(h) = j
        End If
    Next j

    ' field -> column index (-1 when an optional header is absent)
    Set fieldCol = NewDict()
    For Each fld In gJ2Hdr.Keys
        h = CStr(gJ2Hdr.Item(CStr(fld)))
        If colIdx.Exists(h) Then
            fieldCol.Item(CStr(fld)) = CLng(colIdx.Item(h))
        Else
            If CBool(gJ2Req.Item(CStr(fld))) Then
                Err.Raise ERR_BASE + 11, "LoadJ2", "Required J2 header '" & h & "' (field " & CStr(fld) & ") was not found in " & path & _
                          ". Headers found: " & Join(hdr, " | ") & ". Fix the [J2_HEADERS] section on CONFIG."
            End If
            fieldCol.Item(CStr(fld)) = -1
        End If
    Next fld

    ReDim out(1 To nLines, 1 To J_COLS)
    Set seen = NewDict()
    n = 0
    For i = hi + 1 To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            fields = ParseCsvLine(CStr(lines(i)), delim)
            flags = ""
            included = True
            n = n + 1
            out(n, J_ROW) = i - LBound(lines) + 1          ' 1-based line number in the file
            srcCcy = UCase$(FieldAt(fields, ColOf(fieldCol, "SourceCurrency")))
            tgtCcy = UCase$(FieldAt(fields, ColOf(fieldCol, "TargetCurrency")))
            action = UCase$(FieldAt(fields, ColOf(fieldCol, "ActionType")))
            tsText = FieldAt(fields, ColOf(fieldCol, "TransactionDateTime"))
            out(n, J_ACTION) = action
            out(n, J_SRCCCY) = srcCcy
            out(n, J_TGTCCY) = tgtCcy
            out(n, J_SRCAMT) = FieldAt(fields, ColOf(fieldCol, "SourceAmount"))
            out(n, J_TGTAMT) = FieldAt(fields, ColOf(fieldCol, "TargetAmount"))
            out(n, J_RATE) = FieldAt(fields, ColOf(fieldCol, "ExchangeRate"))
            out(n, J_SRCACCT) = FieldAt(fields, ColOf(fieldCol, "SourceAccount"))
            out(n, J_TGTACCT) = FieldAt(fields, ColOf(fieldCol, "TargetAccount"))
            out(n, J_CHANNEL) = UCase$(FieldAt(fields, ColOf(fieldCol, "Source")))

            okTs = TryParseTimestamp(tsText, ts)
            If okTs Then
                out(n, J_TS) = ts
                out(n, J_DATE) = CDate(Int(CDbl(ts)))
                out(n, J_TIME) = Format$(ts, "hh:nn:ss")
                bd = BookingDateOf(ts)
                out(n, J_BOOK) = bd
            Else
                out(n, J_TS) = "'" & tsText          ' leading apostrophe: Excel keeps the text as typed, never re-parses it as a date
                AppendFlag flags, "TIMESTAMP_UNREADABLE"
                included = False
            End If

            srcAmt = 0: tgtAmt = 0: idrAmt = 0: fcyAmt = 0
            okSrc = TryParseNumber(FieldAt(fields, ColOf(fieldCol, "SourceAmount")), srcAmt)
            If Not okSrc Then
                AppendFlag flags, "SOURCE_AMOUNT_NOT_NUMERIC"
                included = False
            End If
            okTgt = TryParseNumber(FieldAt(fields, ColOf(fieldCol, "TargetAmount")), tgtAmt)
            If Not okTgt Then
                AppendFlag flags, "TARGET_AMOUNT_NOT_NUMERIC"
                included = False
            End If
            If Not gDir.Exists(action) Then
                AppendFlag flags, "UNKNOWN_ACTION_TYPE"
                included = False
            End If

            fcy = ""
            If srcCcy = localCcy And tgtCcy <> localCcy And Len(tgtCcy) > 0 Then
                fcy = tgtCcy
                If okSrc Then idrAmt = srcAmt
                If okTgt Then fcyAmt = tgtAmt
                If action = "BANK BUY" Then AppendFlag flags, "DIRECTION_CURRENCY_INCONSISTENT"
            ElseIf tgtCcy = localCcy And srcCcy <> localCcy And Len(srcCcy) > 0 Then
                fcy = srcCcy
                If okTgt Then idrAmt = tgtAmt
                If okSrc Then fcyAmt = srcAmt
                If action = "BANK SELL" Then AppendFlag flags, "DIRECTION_CURRENCY_INCONSISTENT"
            Else
                AppendFlag flags, "NO_IDR_LEG_OR_CROSS_CURRENCY"
                included = False
            End If
            out(n, J_FCY) = fcy
            If Len(fcy) > 0 And okSrc And okTgt Then
                out(n, J_IDR) = idrAmt
                out(n, J_FCYAMT) = fcyAmt
                If idrAmt <= 0 Or fcyAmt <= 0 Then
                    AppendFlag flags, "NON_POSITIVE_AMOUNT"
                    included = False
                End If
            End If

            If okTs Then
                frac = CDbl(ts) - Int(CDbl(ts))
                inHours = False
                If hasOpen Then
                    If IsBusinessDay(CDate(Int(CDbl(ts)))) Then
                        If frac >= mopen - 0.0000005 And frac < cutoff - 0.0000005 Then inHours = True
                    End If
                End If
                If inHours Then
                    AppendFlag flags, "IN_HOURS"
                    If excludeInHours Then included = False
                End If
                dupKey = CStr(out(n, J_SRCACCT)) & "|" & Format$(ts, "yyyy-mm-dd hh:nn:ss")
                If seen.Exists(dupKey) Then
                    AppendFlag flags, "DUPLICATE_ACCOUNT_TIMESTAMP"
                    included = False
                Else
                    seen.Item(dupKey) = True
                End If
            End If

            out(n, J_FLAGS) = flags
            out(n, J_INCL) = IIf(included, "Y", "N")
        End If
    Next i
    If n = 0 Then Err.Raise ERR_BASE + 10, "LoadJ2", "The J2 file has a header but no data rows: " & path

    ' write J2_RAW (text formats first, so amounts and account numbers are never re-interpreted by Excel)
    ClearBelow ws, HDR_ROW + 1
    ws.Range(ws.Cells(HDR_ROW + 1, J_SRCAMT), ws.Cells(HDR_ROW + n, J_RATE)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, J_SRCACCT), ws.Cells(HDR_ROW + n, J_TGTACCT)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, J_TIME), ws.Cells(HDR_ROW + n, J_TIME)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(HDR_ROW + n, J_COLS)).Value = out
    ws.Range(ws.Cells(HDR_ROW + 1, J_TS), ws.Cells(HDR_ROW + n, J_TS)).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    ws.Range(ws.Cells(HDR_ROW + 1, J_DATE), ws.Cells(HDR_ROW + n, J_DATE)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(HDR_ROW + 1, J_BOOK), ws.Cells(HDR_ROW + n, J_BOOK)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(HDR_ROW + 1, J_IDR), ws.Cells(HDR_ROW + n, J_IDR)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(HDR_ROW + 1, J_FCYAMT), ws.Cells(HDR_ROW + n, J_FCYAMT)).NumberFormat = "#,##0.00"
    ws.Cells(2, 1).Value = "File: " & path & "  |  loaded " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  " & n & " rows"

    WriteJ2Checks out, n, path
    LoadJ2 = n
End Function

' ---------------------------------------------------------------------
Private Sub WriteJ2Checks(ByRef out As Variant, ByVal n As Long, ByVal path As String)
    Dim ws As Worksheet
    Dim i As Long, k As Long, r As Long, nIncl As Long, nFlag As Long
    Dim counts As clsDict
    Dim flagList As Variant, f As Variant, key As Variant, keyList As Variant
    Dim tbl As Variant
    Dim names As Variant
    Dim nKeys As Long, freeRows As Long
    Dim rest As String

    Set ws = GetSheet(SH_J2CHECKS)
    ClearBelow ws, HDR_ROW + 1
    ' restore the flagged-rows table header (ClearBelow removed it)
    names = Array("CSV row", "Flags", "Included in totals", "Action type", "Source ccy", "Target ccy", "Timestamp text", "Detail")
    For k = 0 To UBound(names)
        ws.Cells(CHECKS_TABLE_HDR, k + 1).Value = names(k)
    Next k
    FormatHeader ws, CHECKS_TABLE_HDR, UBound(names) + 1

    Set counts = NewDict()
    nIncl = 0
    nFlag = 0
    For i = 1 To n
        If CStr(out(i, J_INCL)) = "Y" Then nIncl = nIncl + 1
        If Len(CStr(out(i, J_FLAGS))) > 0 Then
            nFlag = nFlag + 1
            flagList = Split(CStr(out(i, J_FLAGS)), ", ")
            For Each f In flagList
                If counts.Exists(CStr(f)) Then
                    counts.Item(CStr(f)) = CLng(counts.Item(CStr(f))) + 1
                Else
                    counts.Item(CStr(f)) = 1
                End If
            Next f
        End If
    Next i

    r = HDR_ROW + 1
    ws.Cells(r, 1).Value = "Rows read": ws.Cells(r, 2).Value = n: ws.Cells(r, 3).Value = "Data rows in the CSV (blank lines skipped)": r = r + 1
    ws.Cells(r, 1).Value = "Rows included in totals": ws.Cells(r, 2).Value = nIncl: ws.Cells(r, 3).Value = "Rows that feed the INPUT_CARD deals": r = r + 1
    ws.Cells(r, 1).Value = "Rows excluded": ws.Cells(r, 2).Value = n - nIncl: ws.Cells(r, 3).Value = "Rows with a blocking flag (see the table below). Fix the source or accept knowingly.": r = r + 1
    ws.Cells(r, 1).Value = "Rows flagged (any flag)": ws.Cells(r, 2).Value = nFlag: ws.Cells(r, 3).Value = "Includes warnings that do not exclude the row (IN_HOURS, DIRECTION_CURRENCY_INCONSISTENT)": r = r + 1
    ' one line per flag type; when the block is full the remaining types share the last free row
    keyList = counts.Keys
    nKeys = counts.Count
    freeRows = (CHECKS_TABLE_HDR - 2) - r + 1
    rest = ""
    For i = 0 To nKeys - 1
        key = keyList(i)
        If i < freeRows - 1 Or (i = freeRows - 1 And nKeys = freeRows) Then
            ws.Cells(r, 1).Value = "  " & CStr(key)
            ws.Cells(r, 2).Value = counts.Item(CStr(key))
            ws.Cells(r, 3).Value = FlagMeaning(CStr(key))
            r = r + 1
        Else
            If Len(rest) > 0 Then rest = rest & "; "
            rest = rest & CStr(key) & " = " & CStr(counts.Item(CStr(key)))
        End If
    Next i
    If Len(rest) > 0 And freeRows >= 1 Then
        ws.Cells(r, 1).Value = "  other flags"
        ws.Cells(r, 3).Value = rest
        r = r + 1
    End If
    ws.Cells(2, 1).Value = "File: " & path & "  |  checked " & Format$(Now, "dd/mm/yyyy hh:nn")

    If nFlag > 0 Then
        ReDim tbl(1 To nFlag, 1 To 8)
        k = 0
        For i = 1 To n
            If Len(CStr(out(i, J_FLAGS))) > 0 Then
                k = k + 1
                tbl(k, 1) = out(i, J_ROW)
                tbl(k, 2) = out(i, J_FLAGS)
                tbl(k, 3) = out(i, J_INCL)
                tbl(k, 4) = out(i, J_ACTION)
                tbl(k, 5) = out(i, J_SRCCCY)
                tbl(k, 6) = out(i, J_TGTCCY)
                If VarType(out(i, J_TS)) = vbDate Then
                    tbl(k, 7) = Format$(out(i, J_TS), "yyyy-mm-dd hh:nn:ss")
                Else
                    tbl(k, 7) = CStr(out(i, J_TS))
                    If Left$(tbl(k, 7), 1) = "'" Then tbl(k, 7) = Mid$(tbl(k, 7), 2)
                End If
                tbl(k, 8) = "src " & CStr(out(i, J_SRCAMT)) & " " & CStr(out(i, J_SRCCCY)) & " -> tgt " & CStr(out(i, J_TGTAMT)) & " " & CStr(out(i, J_TGTCCY)) & " (acct " & CStr(out(i, J_SRCACCT)) & ")"
            End If
        Next i
        ws.Range(ws.Cells(CHECKS_TABLE_HDR + 1, 7), ws.Cells(CHECKS_TABLE_HDR + nFlag, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(CHECKS_TABLE_HDR + 1, 1), ws.Cells(CHECKS_TABLE_HDR + nFlag, 8)).Value = tbl
    Else
        ws.Cells(CHECKS_TABLE_HDR + 1, 1).Value = "No row was flagged."
    End If
End Sub

Private Function FlagMeaning(ByVal flag As String) As String
    Select Case flag
        Case "TIMESTAMP_UNREADABLE": FlagMeaning = "Transaction Date Time could not be read (excluded). Check J2DateOrder on CONFIG."
        Case "SOURCE_AMOUNT_NOT_NUMERIC": FlagMeaning = "Source Amount is not a number, for example a value that landed as a time (excluded)."
        Case "TARGET_AMOUNT_NOT_NUMERIC": FlagMeaning = "Target Amount is not a number (excluded)."
        Case "UNKNOWN_ACTION_TYPE": FlagMeaning = "Action Type is not in [DIRECTIONS] on CONFIG (excluded)."
        Case "NO_IDR_LEG_OR_CROSS_CURRENCY": FlagMeaning = "Neither leg is the local currency (excluded)."
        Case "NON_POSITIVE_AMOUNT": FlagMeaning = "An amount is zero or negative (excluded)."
        Case "DUPLICATE_ACCOUNT_TIMESTAMP": FlagMeaning = "Same source account and timestamp as an earlier row (excluded as a duplicate)."
        Case "IN_HOURS": FlagMeaning = "Business day between MarketOpenTime and CutoffTime. Included unless ExcludeInHours = Y."
        Case "DIRECTION_CURRENCY_INCONSISTENT": FlagMeaning = "Action Type does not fit the source/target currencies (included, check the row)."
        Case Else: FlagMeaning = ""
    End Select
End Function

' ---------------------------------------------------------------------
' Aggregates J2_RAW (Included = Y) into expected deals. Returns the count.
' ---------------------------------------------------------------------
Public Function AggregateFromJ2Raw(ByRef deals As Variant) As Long
    Dim ws As Worksheet
    Dim lastRow As Long, n As Long, i As Long, k As Long, nd As Long
    Dim data As Variant
    Dim idx As clsDict
    Dim key As String, action As String, fcy As String
    Dim bd As Date, ts As Date
    Dim margin As Double, decimals As Long
    Dim a As Variant
    Dim tmp As Variant
    Dim c As Long, swapped As Boolean
    Dim idrV As Double, fcyV As Double

    Set ws = GetSheet(SH_J2RAW)
    lastRow = LastRowIn(ws, J_ROW)          ' column 1 (CSV row) is filled on every data row
    If lastRow <= HDR_ROW Then Err.Raise ERR_BASE + 12, "AggregateFromJ2Raw", "J2_RAW is empty. Run RunBeforeInput first."
    n = lastRow - HDR_ROW
    ' the range spans J_COLS columns, so .Value is a 2D array even when n = 1
    data = ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(lastRow, J_COLS)).Value

    ' pass 1: keys
    Set idx = NewDict()
    nd = 0
    For i = 1 To n
        If NormText(data(i, J_INCL)) = "Y" Then
            If Not TryParseDateAny(data(i, J_BOOK), "DMY", bd) Then
                Err.Raise ERR_BASE + 15, "AggregateFromJ2Raw", "J2_RAW row " & (HDR_ROW + i) & " has no readable booking date. Run RunBeforeInput again."
            End If
            key = DateKey(bd) & "|" & NormText(data(i, J_FCY)) & "|" & NormText(data(i, J_ACTION))
            If Not idx.Exists(key) Then
                nd = nd + 1
                idx.Item(key) = nd
            End If
        End If
    Next i
    If nd = 0 Then Err.Raise ERR_BASE + 13, "AggregateFromJ2Raw", "No J2 row is included in the totals. See J2_CHECKS."

    ReDim deals(1 To nd, 1 To D_COLS)
    ' pass 2: accumulate
    For i = 1 To n
        If NormText(data(i, J_INCL)) = "Y" Then
            If Not TryParseDateAny(data(i, J_BOOK), "DMY", bd) Then
                Err.Raise ERR_BASE + 15, "AggregateFromJ2Raw", "J2_RAW row " & (HDR_ROW + i) & " has no readable booking date. Run RunBeforeInput again."
            End If
            If Not TryNumFromVariant(data(i, J_IDR), idrV) Then
                Err.Raise ERR_BASE + 15, "AggregateFromJ2Raw", "J2_RAW row " & (HDR_ROW + i) & " has no numeric IDR amount. Run RunBeforeInput again."
            End If
            If Not TryNumFromVariant(data(i, J_FCYAMT), fcyV) Then
                Err.Raise ERR_BASE + 15, "AggregateFromJ2Raw", "J2_RAW row " & (HDR_ROW + i) & " has no numeric FCY amount. Run RunBeforeInput again."
            End If
            fcy = NormText(data(i, J_FCY))
            action = NormText(data(i, J_ACTION))
            key = DateKey(bd) & "|" & fcy & "|" & action
            k = CLng(idx.Item(key))
            If VarType(data(i, J_TS)) = vbDate Then
                ts = CDate(data(i, J_TS))
            Else
                ts = bd
            End If
            If IsEmpty(deals(k, D_KEY)) Then
                deals(k, D_KEY) = key
                deals(k, D_DATE) = bd
                deals(k, D_FCY) = fcy
                deals(k, D_ACTION) = action
                deals(k, D_ROWS) = 0&
                deals(k, D_IDR) = 0#
                deals(k, D_FCYAMT) = 0#
                deals(k, D_CARD) = 0&
                deals(k, D_FIRST) = ts
                deals(k, D_LAST) = ts
                deals(k, D_TYPED) = ""
            End If
            deals(k, D_ROWS) = CLng(deals(k, D_ROWS)) + 1
            deals(k, D_IDR) = CDbl(deals(k, D_IDR)) + idrV
            deals(k, D_FCYAMT) = CDbl(deals(k, D_FCYAMT)) + fcyV
            If NormText(data(i, J_CHANNEL)) = "CARD" Then deals(k, D_CARD) = CLng(deals(k, D_CARD)) + 1
            If ts < CDate(deals(k, D_FIRST)) Then deals(k, D_FIRST) = ts
            If ts > CDate(deals(k, D_LAST)) Then deals(k, D_LAST) = ts
        End If
    Next i

    ' derived figures
    For k = 1 To nd
        MarginFor CStr(deals(k, D_FCY)), margin, decimals
        deals(k, D_MARGIN) = margin
        deals(k, D_DEC) = decimals
        If CDbl(deals(k, D_FCYAMT)) <= 0 Then Err.Raise ERR_BASE + 14, "AggregateFromJ2Raw", "FCY total is zero for " & CStr(deals(k, D_KEY))
        deals(k, D_WRATE) = CDbl(deals(k, D_IDR)) / CDbl(deals(k, D_FCYAMT))
        deals(k, D_APPRATE) = RoundHalfUp(CDbl(deals(k, D_WRATE)), decimals)
        If Not gDir.Exists(CStr(deals(k, D_ACTION))) Then Err.Raise ERR_BASE + 16, "AggregateFromJ2Raw", "Action type '" & CStr(deals(k, D_ACTION)) & "' is not in [DIRECTIONS] on CONFIG."
        a = gDir.Item(CStr(deals(k, D_ACTION)))
        deals(k, D_BANKACTION) = CStr(a(0))
        deals(k, D_CCY1) = IIf(CStr(a(1)) = "FCY", CStr(deals(k, D_FCY)), CStr(a(1)))
        deals(k, D_CCY2) = IIf(CStr(a(2)) = "FCY", CStr(deals(k, D_FCY)), CStr(a(2)))
        deals(k, D_SIDE) = CStr(a(3))
        deals(k, D_CUSTBUYS) = IIf(CStr(a(4)) = "FCY", CStr(deals(k, D_FCY)), CStr(a(4)))
        deals(k, D_BASE) = CDbl(deals(k, D_APPRATE)) + CDbl(a(5)) * margin
        If CDbl(deals(k, D_APPRATE)) > 0 Then
            deals(k, D_IMPLIED) = RoundHalfUp(CDbl(deals(k, D_IDR)) / CDbl(deals(k, D_APPRATE)), 2)
        Else
            deals(k, D_IMPLIED) = 0#
        End If
        deals(k, D_MARGINIDR) = RoundHalfUp(margin * CDbl(deals(k, D_FCYAMT)), 0)
    Next k

    ' sort by booking date, FCY, direction order (simple bubble sort; the list is short)
    ReDim tmp(1 To D_COLS)
    Do
        swapped = False
        For k = 1 To nd - 1
            If DealAfter(deals, k, k + 1) Then
                For c = 1 To D_COLS
                    tmp(c) = deals(k, c)
                    deals(k, c) = deals(k + 1, c)
                    deals(k + 1, c) = tmp(c)
                Next c
                swapped = True
            End If
        Next k
    Loop While swapped
    AggregateFromJ2Raw = nd
End Function

Private Function DealAfter(ByRef deals As Variant, ByVal i As Long, ByVal j As Long) As Boolean
    Dim oi As Long, oj As Long
    If CDate(deals(i, D_DATE)) <> CDate(deals(j, D_DATE)) Then
        DealAfter = (CDate(deals(i, D_DATE)) > CDate(deals(j, D_DATE)))
        Exit Function
    End If
    If CStr(deals(i, D_FCY)) <> CStr(deals(j, D_FCY)) Then
        DealAfter = (CStr(deals(i, D_FCY)) > CStr(deals(j, D_FCY)))
        Exit Function
    End If
    oi = 0: oj = 0
    If gDirOrder.Exists(CStr(deals(i, D_ACTION))) Then oi = CLng(gDirOrder.Item(CStr(deals(i, D_ACTION))))
    If gDirOrder.Exists(CStr(deals(j, D_ACTION))) Then oj = CLng(gDirOrder.Item(CStr(deals(j, D_ACTION))))
    DealAfter = (oi > oj)
End Function

' ---------------------------------------------------------------------
' Loads the FOX download into FOX_RAW. Returns the number of rows; the
' rows are also returned in foxArr (1..m, 1..F_COLS).
' ---------------------------------------------------------------------
Public Function LoadFox(ByVal path As String, ByRef foxArr As Variant) As Long
    Dim wbFox As Workbook
    Dim wb As Workbook
    Dim wsFox As Worksheet
    Dim data As Variant
    Dim ur As Range
    Dim lastRow As Long, lastCol As Long, r As Long, c As Long, hdrRow As Long, m As Long, scanRows As Long
    Dim colIdx As clsDict, fieldCol As clsDict
    Dim h As String, must As String, localCcy As String, cpty As String, flags As String, src As String, negMeans As String, other As String
    Dim fld As Variant, v As Variant
    Dim c1 As String, c2 As String
    Dim a1 As Double, a2 As Double, rt As Double
    Dim ok1 As Boolean, ok2 As Boolean, okr As Boolean, anyNeg As Boolean, anyContent As Boolean
    Dim dVal As Date, dBus As Date
    Dim errNo As Long, errDesc As String
    Dim ws As Worksheet
    Dim foxDelim As String, foxOrder As String
    Dim wasOpen As Boolean
    Dim nBefore As Long
    Dim anyNegFcy As Boolean, anyNegIdr As Boolean, signLeg As String

    must = UCase$(Cfg("FoxHeaderMustContain"))
    localCcy = UCase$(Cfg("LocalCurrency"))
    cpty = UCase$(Cfg("CounterpartyName"))
    foxOrder = CfgOr("FoxDateOrder", "DMY")
    scanRows = CLng(CfgNumOr("MaxHeaderScanRows", 30))
    If scanRows < 1 Then scanRows = 30
    anyNeg = False
    anyNegFcy = False
    anyNegIdr = False
    anyContent = False
    wasOpen = False

    If IsTextPath(path) Then
        ' .csv / .txt: read the text directly with the CONFIG delimiter, never through Excel,
        ' so the regional settings of the laptop cannot change amounts or dates
        foxDelim = CfgOr("FoxCsvDelimiter", "")
        If Len(foxDelim) = 0 Then foxDelim = CfgOr("CsvDelimiter", ",")
        If UCase$(foxDelim) = "TAB" Then foxDelim = vbTab
        If Len(foxDelim) = 0 Then foxDelim = ","
        TextFileToArray path, foxDelim, data, lastRow, lastCol
        If lastRow < 2 Or lastCol < 2 Then Err.Raise ERR_BASE + 20, "LoadFox", "The FOX file looks empty: " & path
    Else
        ' a workbook that is already open in this Excel is read in place and left open
        For Each wb In Application.Workbooks
            If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
                Set wbFox = wb
                wasOpen = True
                Exit For
            End If
        Next wb
        If wbFox Is Nothing Then GrantMacAccess path
        nBefore = Application.Workbooks.Count
        On Error GoTo Fail
        If wbFox Is Nothing Then
            Set wbFox = Application.Workbooks.Open(FileName:=path, ReadOnly:=True, UpdateLinks:=0)
            ' when Excel handed back a workbook that was already open (OneDrive paths show as URLs in FullName), leave it open
            If Application.Workbooks.Count = nBefore Then wasOpen = True
        End If
        Set wsFox = wbFox.Worksheets(1)
        Set ur = wsFox.UsedRange
        lastRow = ur.Row + ur.Rows.Count - 1
        lastCol = ur.Column + ur.Columns.Count - 1
        If lastRow < 2 Or lastCol < 2 Then Err.Raise ERR_BASE + 20, "LoadFox", "The FOX file looks empty: " & path
        data = wsFox.Range(wsFox.Cells(1, 1), wsFox.Cells(lastRow, lastCol)).Value
        Set ur = Nothing
        Set wsFox = Nothing
        If Not wasOpen Then wbFox.Close SaveChanges:=False
        Set wbFox = Nothing
        On Error GoTo 0
    End If

    ' header row = first row containing FoxHeaderMustContain
    hdrRow = 0
    If scanRows > lastRow Then scanRows = lastRow
    For r = 1 To scanRows
        For c = 1 To lastCol
            If NormText(data(r, c)) = must Then
                hdrRow = r
                Exit For
            End If
        Next c
        If hdrRow > 0 Then Exit For
    Next r
    If hdrRow = 0 Then Err.Raise ERR_BASE + 21, "LoadFox", "No header row containing '" & must & "' was found in the first " & scanRows & " rows of " & path

    Set colIdx = NewDict()
    For c = 1 To lastCol
        h = NormText(data(hdrRow, c))
        If Len(h) > 0 Then
            If Not colIdx.Exists(h) Then colIdx.Item(h) = c
        End If
    Next c
    Set fieldCol = NewDict()
    For Each fld In gFoxHdr.Keys
        h = CStr(gFoxHdr.Item(CStr(fld)))
        If colIdx.Exists(h) Then
            fieldCol.Item(CStr(fld)) = CLng(colIdx.Item(h))
        Else
            If CBool(gFoxReq.Item(CStr(fld))) Then
                Err.Raise ERR_BASE + 22, "LoadFox", "Required FOX header '" & h & "' (field " & CStr(fld) & ") was not found on row " & hdrRow & " of " & path & ". Fix the [FOX_HEADERS] section on CONFIG."
            End If
            fieldCol.Item(CStr(fld)) = 0
        End If
    Next fld

    ReDim foxArr(1 To lastRow, 1 To F_COLS)
    m = 0
    For r = hdrRow + 1 To lastRow
        v = FoxCell(data, r, fieldCol, "ContNo")
        If Len(NormText(v)) > 0 Then
            m = m + 1
            flags = ""
            foxArr(m, F_ROW) = r
            foxArr(m, F_CONTNO) = NormText(v)
            foxArr(m, F_PKG) = CStrSafe(FoxCell(data, r, fieldCol, "PackageNo"))
            foxArr(m, F_PARTYNAME) = NormText(FoxCell(data, r, fieldCol, "PartyName"))
            foxArr(m, F_PARTY) = NormText(FoxCell(data, r, fieldCol, "Party"))
            foxArr(m, F_CONTENT) = NormText(FoxCell(data, r, fieldCol, "Content"))
            foxArr(m, F_ST) = CStrSafe(FoxCell(data, r, fieldCol, "Status"))
            foxArr(m, F_ISCPTY) = IIf(CStr(foxArr(m, F_PARTYNAME)) = cpty, "Y", "N")
            foxArr(m, F_INDATES) = ""
            foxArr(m, F_DIR) = ""
            c1 = NormText(FoxCell(data, r, fieldCol, "CCY1"))
            c2 = NormText(FoxCell(data, r, fieldCol, "CCY2"))
            a1 = 0: a2 = 0: rt = 0
            ok1 = TryNumFromVariant(FoxCell(data, r, fieldCol, "CCY1Amount"), a1)
            ok2 = TryNumFromVariant(FoxCell(data, r, fieldCol, "CCY2Amount"), a2)
            okr = TryNumFromVariant(FoxCell(data, r, fieldCol, "AppRate"), rt)
            If Not (ok1 And ok2 And okr) Then AppendFlag flags, "AMOUNT_OR_RATE_NOT_NUMERIC"
            If okr Then foxArr(m, F_RATE) = rt
            If c1 = localCcy And c2 <> localCcy And Len(c2) > 0 Then
                foxArr(m, F_FCY) = c2
                If ok1 Then foxArr(m, F_IDRSIGNED) = a1
                If ok2 Then foxArr(m, F_FCYSIGNED) = a2
            ElseIf c2 = localCcy And c1 <> localCcy And Len(c1) > 0 Then
                foxArr(m, F_FCY) = c1
                If ok2 Then foxArr(m, F_IDRSIGNED) = a2
                If ok1 Then foxArr(m, F_FCYSIGNED) = a1
            Else
                foxArr(m, F_FCY) = ""
                AppendFlag flags, "NO_IDR_LEG_OR_CROSS_CURRENCY"
            End If
            If Not IsEmpty(foxArr(m, F_IDRSIGNED)) Then
                foxArr(m, F_IDR) = Abs(CDbl(foxArr(m, F_IDRSIGNED)))
                If CDbl(foxArr(m, F_IDRSIGNED)) < 0 Then anyNeg = True: anyNegIdr = True
            End If
            If Not IsEmpty(foxArr(m, F_FCYSIGNED)) Then
                foxArr(m, F_FCYAMT) = Abs(CDbl(foxArr(m, F_FCYSIGNED)))
                If CDbl(foxArr(m, F_FCYSIGNED)) < 0 Then anyNeg = True: anyNegFcy = True
            End If
            If InStr(CStr(foxArr(m, F_CONTENT)), "BUY") > 0 Or InStr(CStr(foxArr(m, F_CONTENT)), "SELL") > 0 Then anyContent = True
            If TryParseDateAny(FoxCell(data, r, fieldCol, "ValDate"), foxOrder, dVal) Then
                foxArr(m, F_VAL) = dVal
            Else
                AppendFlag flags, "VAL_DATE_UNREADABLE"
            End If
            v = FoxCell(data, r, fieldCol, "BusDate")
            If Len(NormText(v)) > 0 Then
                If TryParseDateAny(v, foxOrder, dBus) Then
                    foxArr(m, F_BOOK) = dBus
                Else
                    AppendFlag flags, "BUS_DATE_UNREADABLE"
                    If Not IsEmpty(foxArr(m, F_VAL)) Then foxArr(m, F_BOOK) = foxArr(m, F_VAL)
                End If
            Else
                If Not IsEmpty(foxArr(m, F_VAL)) Then foxArr(m, F_BOOK) = foxArr(m, F_VAL)
            End If
            foxArr(m, F_FLAGS) = flags
        End If
    Next r
    If m = 0 Then Err.Raise ERR_BASE + 23, "LoadFox", "The FOX file has a header row but no rows with a Cont.No: " & path

    ' direction of each FOX row
    src = UCase$(CfgOr("FoxDirectionSource", "AUTO"))
    If src = "AUTO" Then
        If anyNeg Then
            src = "SIGN"
        ElseIf anyContent Then
            src = "CONTENT"
        Else
            src = "NONE"
        End If
    End If
    negMeans = UCase$(CfgOr("FoxNegativeFcyMeans", "BANK SELL"))
    other = IIf(negMeans = "BANK SELL", "BANK BUY", "BANK SELL")
    ' which leg carries the sign: the FCY leg when any FCY amount is negative, else the IDR leg
    ' (a negative IDR amount means the bank pays IDR, i.e. the opposite of a negative FCY amount)
    signLeg = "FCY"
    If Not anyNegFcy And anyNegIdr Then signLeg = "IDR"
    For r = 1 To m
        If src = "SIGN" Then
            If signLeg = "FCY" Then
                If Not IsEmpty(foxArr(r, F_FCYSIGNED)) Then
                    foxArr(r, F_DIR) = IIf(CDbl(foxArr(r, F_FCYSIGNED)) < 0, negMeans, other)
                End If
            Else
                If Not IsEmpty(foxArr(r, F_IDRSIGNED)) Then
                    foxArr(r, F_DIR) = IIf(CDbl(foxArr(r, F_IDRSIGNED)) < 0, other, negMeans)
                End If
            End If
        ElseIf src = "CONTENT" Then
            If InStr(CStr(foxArr(r, F_CONTENT)), "BUY") > 0 Then
                foxArr(r, F_DIR) = "BANK BUY"
            ElseIf InStr(CStr(foxArr(r, F_CONTENT)), "SELL") > 0 Then
                foxArr(r, F_DIR) = "BANK SELL"
            End If
        End If
    Next r

    ' write FOX_RAW (first F_SHEETCOLS columns)
    Set ws = GetSheet(SH_FOXRAW)
    ClearBelow ws, HDR_ROW + 1
    ws.Range(ws.Cells(HDR_ROW + 1, F_CONTNO), ws.Cells(HDR_ROW + m, F_CONTENT)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, F_DIR), ws.Cells(HDR_ROW + m, F_FLAGS)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(HDR_ROW + m, F_SHEETCOLS)).Value = foxArr
    ws.Range(ws.Cells(HDR_ROW + 1, F_BOOK), ws.Cells(HDR_ROW + m, F_VAL)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(HDR_ROW + 1, F_IDR), ws.Cells(HDR_ROW + m, F_IDR)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(HDR_ROW + 1, F_FCYAMT), ws.Cells(HDR_ROW + m, F_FCYAMT)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(HDR_ROW + 1, F_RATE), ws.Cells(HDR_ROW + m, F_RATE)).NumberFormat = "#,##0.00"
    ws.Cells(2, 1).Value = "File: " & path & "  |  loaded " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  header on row " & hdrRow & "  |  " & m & " rows  |  direction source: " & src & IIf(src = "SIGN", " (" & signLeg & " leg)", "")
    LoadFox = m
    Exit Function

Fail:
    errNo = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If (Not wbFox Is Nothing) And (Not wasOpen) Then wbFox.Close SaveChanges:=False
    Set wbFox = Nothing
    On Error GoTo 0
    Err.Raise errNo, "LoadFox", "Could not open or read the FOX file " & path & ": " & errDesc
End Function

' Cell value of a mapped field on a data row; Empty when the field is not mapped.
Private Function FoxCell(ByRef data As Variant, ByVal r As Long, ByVal fieldCol As clsDict, ByVal field As String) As Variant
    Dim c As Long
    If Not fieldCol.Exists(field) Then Exit Function
    c = CLng(fieldCol.Item(field))
    If c < 1 Then Exit Function
    If c > UBound(data, 2) Then Exit Function
    If IsError(data(r, c)) Then Exit Function
    FoxCell = data(r, c)
End Function

Public Function CStrSafe(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbSingle Or VarType(v) = vbInteger Then
        CStrSafe = Format$(v, "0")
    Else
        CStrSafe = Trim$(CStr(v))
    End If
End Function

' Column index of a J2 field, -1 when the field is not mapped at all.
Private Function ColOf(ByVal fieldCol As clsDict, ByVal field As String) As Long
    ColOf = -1
    If fieldCol Is Nothing Then Exit Function
    If Not fieldCol.Exists(field) Then Exit Function
    ColOf = CLng(fieldCol.Item(field))
End Function

' True for files that are read as text (.csv, .txt, .tsv, .prn) instead of through Workbooks.Open.
' Only the file name is inspected, so a dot in a folder name does not matter.
Private Function IsTextPath(ByVal path As String) As Boolean
    Dim ext As String, fname As String
    Dim p As Long
    fname = path
    p = InStrRev(fname, "/")
    If p > 0 Then fname = Mid$(fname, p + 1)
    p = InStrRev(fname, "\")
    If p > 0 Then fname = Mid$(fname, p + 1)
    p = InStrRev(fname, ".")
    If p = 0 Then Exit Function
    ext = LCase$(Trim$(Mid$(fname, p + 1)))
    IsTextPath = (ext = "csv" Or ext = "txt" Or ext = "tsv" Or ext = "prn")
End Function

' Reads a delimited text file into a 2D array (1..rows, 1..cols) of trimmed strings.
' Blank lines are kept as empty rows so the row numbers on FOX_RAW match the file.
Private Sub TextFileToArray(ByVal path As String, ByVal delim As String, ByRef data As Variant, ByRef lastRow As Long, ByRef lastCol As Long)
    Dim lines As Variant, fields As Variant
    Dim parsed() As Variant
    Dim i As Long, j As Long, n As Long, maxCols As Long, nFields As Long
    lines = SplitLines(ReadTextFile(path))
    n = UBound(lines) - LBound(lines) + 1
    Do While n > 0                                   ' drop trailing blank lines
        If Len(Trim$(lines(LBound(lines) + n - 1))) > 0 Then Exit Do
        n = n - 1
    Loop
    If n = 0 Then Err.Raise ERR_BASE + 20, "TextFileToArray", "The FOX file is empty: " & path
    ReDim parsed(1 To n)
    maxCols = 1
    For i = 1 To n
        fields = ParseCsvLine(CStr(lines(LBound(lines) + i - 1)), delim)
        parsed(i) = fields
        nFields = UBound(fields) - LBound(fields) + 1
        If nFields > maxCols Then maxCols = nFields
    Next i
    ReDim data(1 To n, 1 To maxCols)
    For i = 1 To n
        fields = parsed(i)
        For j = LBound(fields) To UBound(fields)
            data(i, j - LBound(fields) + 1) = Trim$(CStr(fields(j)))
        Next j
    Next i
    lastRow = n
    lastCol = maxCols
End Sub
