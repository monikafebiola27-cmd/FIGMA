Attribute VB_Name = "modFC_Build"
Option Explicit
' =====================================================================
' FOX_Check  |  modFC_Build
' Writes INPUT_CARD, BLOTTER, REVAL and LOG from the expected deals and
' the FOX rows. Also the small sheet helpers shared by the loaders.
' =====================================================================

' REVAL / LOG columns
Public Const R_DATE As Long = 1
Public Const R_FCY As Long = 2
Public Const R_DIR As Long = 3
Public Const R_STATUS As Long = 4
Public Const R_CHECKS As Long = 5
Public Const R_J2ROWS As Long = 6
Public Const R_J2IDR As Long = 7
Public Const R_J2FCY As Long = 8
Public Const R_EXPRATE As Long = 9
Public Const R_FOXCONT As Long = 10
Public Const R_TYPED As Long = 11
Public Const R_FOXIDR As Long = 12
Public Const R_FOXFCY As Long = 13
Public Const R_FOXRATE As Long = 14
Public Const R_FOXVAL As Long = 15
Public Const R_DIDR As Long = 16
Public Const R_DFCYJ2 As Long = 17
Public Const R_DFCYIMP As Long = 18
Public Const R_DRATE As Long = 19
Public Const R_DVAL As Long = 20
Public Const R_WARN As Long = 21
Public Const R_MARGIN As Long = 22
Public Const R_COLS As Long = 22

Private Const CARD_KEY_COL As Long = 3        ' column C of a card header row holds the deal key
Private Const LBL_CONTNO As String = "FOX Cont.No (type here after booking)"
Private Const LBL_PKG As String = "FOX Package No (optional)"

' ---------------------------------------------------------------------
Public Sub ClearBelow(ByVal ws As Worksheet, ByVal fromRow As Long)
    If fromRow < 1 Then fromRow = 1
    If fromRow > ws.Rows.Count Then Exit Sub
    ws.Range(ws.Rows(fromRow), ws.Rows(ws.Rows.Count)).Clear
End Sub

Public Sub FormatHeader(ByVal ws As Worksheet, ByVal r As Long, ByVal nCols As Long)
    If nCols < 1 Then nCols = 1
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, nCols))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 61)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub

Private Sub FormatSubHeader(ByVal ws As Worksheet, ByVal r As Long, ByVal nCols As Long)
    If nCols < 1 Then nCols = 1
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, nCols))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(60, 141, 90)
    End With
End Sub

Private Function AmountOfCcy(ByRef deals As Variant, ByVal k As Long, ByVal ccy As String, ByVal localCcy As String) As Double
    If UCase$(Trim$(ccy)) = localCcy Then
        AmountOfCcy = CDbl(deals(k, D_IDR))
    Else
        AmountOfCcy = CDbl(deals(k, D_FCYAMT))
    End If
End Function

' ---------------------------------------------------------------------
' INPUT_CARD: summary table (one row per deal) + one card per deal in
' the order of the FOX screen. The Cont.No is typed in the card; the
' summary column K shows it through a formula.
' ---------------------------------------------------------------------
Public Sub WriteInputCard(ByRef deals As Variant, ByVal nd As Long, ByVal j2File As String)
    Dim ws As Worksheet
    Dim k As Long, r As Long, b As Long, i As Long, contRow As Long
    Dim summary As Variant
    Dim margin As Double
    Dim localCcy As String, ccy1 As String, ccy2 As String

    Set ws = GetSheet(SH_CARD)
    ClearBelow ws, HDR_ROW + 1
    If nd < 1 Then
        ws.Cells(2, 1).Value = "J2 file: " & j2File & "  |  built " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  no deals."
        Exit Sub
    End If
    localCcy = UCase$(Trim$(Cfg("LocalCurrency")))

    ReDim summary(1 To nd, 1 To 10)
    For k = 1 To nd
        summary(k, 1) = "Deal " & k & " of " & nd
        summary(k, 2) = deals(k, D_DATE)
        summary(k, 3) = deals(k, D_FCY)
        summary(k, 4) = deals(k, D_ACTION)
        summary(k, 5) = deals(k, D_ROWS)
        summary(k, 6) = deals(k, D_IDR)
        summary(k, 7) = deals(k, D_FCYAMT)
        summary(k, 8) = deals(k, D_APPRATE)
        summary(k, 9) = deals(k, D_BASE)
        summary(k, 10) = deals(k, D_SIDE)
    Next k
    ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(HDR_ROW + nd, 10)).Value = summary
    ws.Range(ws.Cells(HDR_ROW + 1, 2), ws.Cells(HDR_ROW + nd, 2)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(HDR_ROW + 1, 6), ws.Cells(HDR_ROW + nd, 6)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(HDR_ROW + 1, 7), ws.Cells(HDR_ROW + nd, 7)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(HDR_ROW + 1, 8), ws.Cells(HDR_ROW + nd, 9)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(HDR_ROW + nd, 11)).Borders.LineStyle = xlContinuous

    ' cards
    b = HDR_ROW + nd + 3
    For k = 1 To nd
        margin = CDbl(deals(k, D_MARGIN))
        ccy1 = CStr(deals(k, D_CCY1))
        ccy2 = CStr(deals(k, D_CCY2))
        ws.Cells(b, 1).Value = "DEAL " & k & " of " & nd & ":  " & Format$(deals(k, D_DATE), "dd/mm/yyyy") & "  " & CStr(deals(k, D_FCY)) & "  " & CStr(deals(k, D_ACTION)) & "  (" & CStr(deals(k, D_BANKACTION)) & ")"
        ws.Cells(b, CARD_KEY_COL).NumberFormat = "@"
        ws.Cells(b, CARD_KEY_COL).Value = CStr(deals(k, D_KEY))
        ws.Cells(b, CARD_KEY_COL).Font.Color = RGB(150, 150, 150)
        ws.Cells(b, CARD_KEY_COL).Font.Size = 8
        FormatSubHeader ws, b, 2
        r = b + 1
        CardLine ws, r, "Date / Bus.Date", deals(k, D_DATE), "dd/mm/yyyy"
        CardLine ws, r, "CCY1", ccy1, "@"
        CardLine ws, r, "CCY2", ccy2, "@"
        CardLine ws, r, "Side", deals(k, D_SIDE), "@"
        CardLine ws, r, "Margin", margin, "0.0#"
        CardLine ws, r, "Val 1", deals(k, D_DATE), "dd/mm/yyyy"
        CardLine ws, r, "CCY1 Amount (" & ccy1 & ")", AmountOfCcy(deals, k, ccy1, localCcy), IIf(UCase$(Trim$(ccy1)) = localCcy, "#,##0", "#,##0.00")
        CardLine ws, r, "CCY2 Amount (" & ccy2 & ")", AmountOfCcy(deals, k, ccy2, localCcy), IIf(UCase$(Trim$(ccy2)) = localCcy, "#,##0", "#,##0.00")
        CardLine ws, r, "App.Rate", deals(k, D_APPRATE), "#,##0.00"
        CardLine ws, r, "Base Rate", deals(k, D_BASE), "#,##0.00"
        For i = 1 To gStaticCount
            CardLine ws, r, CStr(gStatic(i, 1)), CStr(gStatic(i, 2)), "@"
        Next i
        ws.Cells(r, 1).Value = "J2 support (not typed into FOX)"
        ws.Cells(r, 1).Font.Italic = True
        r = r + 1
        CardLine ws, r, "J2 rows (of which CARD)", CStr(deals(k, D_ROWS)) & " (" & CStr(deals(k, D_CARD)) & ")", "@"
        CardLine ws, r, "J2 IDR total", deals(k, D_IDR), "#,##0"
        CardLine ws, r, "J2 " & CStr(deals(k, D_FCY)) & " total", deals(k, D_FCYAMT), "#,##0.00"
        CardLine ws, r, "Weighted rate (unrounded)", deals(k, D_WRATE), "#,##0.0000"
        CardLine ws, r, "Implied " & CStr(deals(k, D_FCY)) & " = IDR / App.Rate", deals(k, D_IMPLIED), "#,##0.00"
        CardLine ws, r, "First / last transaction", Format$(deals(k, D_FIRST), "dd/mm hh:nn") & " / " & Format$(deals(k, D_LAST), "dd/mm hh:nn"), "@"
        CardLine ws, r, "Margin x " & CStr(deals(k, D_FCY)) & " (info)", deals(k, D_MARGINIDR), "#,##0"
        contRow = r
        CardLine ws, r, LBL_CONTNO, "", "@"
        ws.Cells(contRow, 2).Interior.Color = RGB(255, 242, 204)
        ws.Cells(contRow, 1).Font.Bold = True
        CardLine ws, r, LBL_PKG, "", "@"
        ws.Cells(r - 1, 2).Interior.Color = RGB(255, 242, 204)
        ws.Range(ws.Cells(b, 1), ws.Cells(r - 1, 2)).Borders.LineStyle = xlContinuous
        ' summary column K mirrors the typed Cont.No
        ws.Cells(HDR_ROW + k, 11).Formula = "=IF(B" & contRow & "=""" & """,""" & """,B" & contRow & ")"
        b = r + 1
    Next k
    ws.Cells(2, 1).Value = "J2 file: " & j2File & "  |  built " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  " & nd & " deals. Type each card into FOX top to bottom, then write the FOX Cont.No into the yellow cell."
End Sub

Private Sub CardLine(ByVal ws As Worksheet, ByRef r As Long, ByVal lbl As String, ByVal v As Variant, ByVal fmt As String)
    ws.Cells(r, 1).Value = lbl
    If Len(fmt) > 0 Then ws.Cells(r, 2).NumberFormat = fmt
    ws.Cells(r, 2).Value = v
    ws.Cells(r, 2).HorizontalAlignment = xlLeft
    r = r + 1
End Sub

' Reads the Cont.No typed on each card back into deals(k, D_TYPED), matched by the key in column C.
Public Sub ReadTypedContNos(ByRef deals As Variant, ByVal nd As Long)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, k As Long, rr As Long
    Dim key As String
    Dim keyIdx As clsDict
    Set ws = GetSheet(SH_CARD)
    Set keyIdx = NewDict()
    For k = 1 To nd
        keyIdx.Item(CStr(deals(k, D_KEY))) = k
        deals(k, D_TYPED) = ""
    Next k
    lastRow = LastRowIn(ws, 1)
    For r = HDR_ROW + 1 To lastRow
        key = CellText(ws.Cells(r, CARD_KEY_COL))
        If Len(key) > 0 Then
            If keyIdx.Exists(key) Then
                k = CLng(keyIdx.Item(key))
                ' the Cont.No line sits below the card header; find it by its label (never by a fixed offset)
                For rr = r + 1 To lastRow
                    If Len(CellText(ws.Cells(rr, 1))) = 0 Then Exit For
                    If StrComp(CellText(ws.Cells(rr, 1)), LBL_CONTNO, vbTextCompare) = 0 Then
                        deals(k, D_TYPED) = CellText(ws.Cells(rr, 2))
                        Exit For
                    End If
                Next rr
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------
' BLOTTER: same layout as the current dealing record, one block per deal,
' BlotterBlocksPerSheet blocks per sheet. Blocks beyond that continue on
' BLOTTER_2, BLOTTER_3 ... which are deleted and recreated on every run.
' No other macro reads the blotter sheets, so adding or removing pages
' has no effect on the rest of the workbook.
' ---------------------------------------------------------------------
Public Sub WriteBlotter(ByRef deals As Variant, ByVal nd As Long)
    Dim ws As Worksheet
    Dim k As Long, r As Long, perSheet As Long, pageNo As Long, onPage As Long, pages As Long
    Dim localCcy As String, perspective As String, cptyName As String, dealerLbl As String

    perSheet = CLng(CfgNumOr("BlotterBlocksPerSheet", 4))
    If perSheet < 1 Then perSheet = 4
    localCcy = UCase$(Trim$(Cfg("LocalCurrency")))
    perspective = UCase$(Trim$(CfgOr("BlotterPerspective", "CUSTOMER")))
    cptyName = CfgOr("CounterpartyName", "")
    dealerLbl = CfgOr("BlotterDealerLabel", "")
    pages = 1
    If nd > 0 Then pages = (nd + perSheet - 1) \ perSheet

    DeleteOverflowBlotters
    Set ws = GetSheet(SH_BLOTTER)
    pageNo = 1
    PrepareBlotterPage ws, deals, nd, 1, pageNo, pages, perSheet
    r = 6
    onPage = 0
    For k = 1 To nd
        If onPage = perSheet Then
            pageNo = pageNo + 1
            Set ws = AddBlotterPage(ws, pageNo)
            PrepareBlotterPage ws, deals, nd, k, pageNo, pages, perSheet
            r = 6
            onPage = 0
        End If
        WriteBlotterBlock ws, r, deals, k, localCcy, perspective, cptyName, dealerLbl
        onPage = onPage + 1
    Next k
End Sub

' Header rows 1..4 of a blotter page (also clears any old blocks on the first page).
Private Sub PrepareBlotterPage(ByVal ws As Worksheet, ByRef deals As Variant, ByVal nd As Long, ByVal firstDeal As Long, _
                               ByVal pageNo As Long, ByVal pages As Long, ByVal perSheet As Long)
    Dim lastDeal As Long
    ClearBelow ws, 6
    ws.Cells(1, 1).Value = "DEALING RECORD"
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(2, 1).Value = "OUTSIDE MARKET HOURS"
    ws.Cells(2, 1).Font.Bold = True
    ws.Cells(3, 1).Value = "Dealer"
    ws.Cells(3, 2).NumberFormat = "@"
    ws.Cells(3, 2).Value = CfgOr("DealerName", "")
    ws.Cells(4, 1).Value = "Date"
    ws.Cells(4, 2).NumberFormat = "dd/mm/yyyy"
    If nd > 0 Then
        ws.Cells(4, 2).Value = deals(firstDeal, D_DATE)
    Else
        ws.Cells(4, 2).Value = ""
    End If
    lastDeal = firstDeal + perSheet - 1
    If lastDeal > nd Then lastDeal = nd
    If nd > 0 Then
        ws.Cells(1, 4).Value = "Page " & pageNo & " of " & pages & ": deals " & firstDeal & " to " & lastDeal & " of " & nd & ". Overflow pages are BLOTTER_2, BLOTTER_3 ... (recreated on every run)."
    Else
        ws.Cells(1, 4).Value = "No deals."
    End If
    ws.Cells(1, 4).Font.Italic = True
    ws.Cells(1, 4).Font.Size = 9
    ws.Columns(1).ColumnWidth = 16
    ws.Columns(2).ColumnWidth = 26
End Sub

' Adds the sheet BLOTTER_<pageNo> right after the previous blotter page.
' Old pages were deleted by DeleteOverflowBlotters, so a sheet that still
' carries the name is somebody else's and is never overwritten.
Private Function AddBlotterPage(ByVal afterWs As Worksheet, ByVal pageNo As Long) As Worksheet
    Dim ws As Worksheet
    Dim nm As String
    nm = SH_BLOTTER & "_" & pageNo
    If SheetExists(nm) Then
        Err.Raise ERR_BASE + 40, "AddBlotterPage", "A sheet named " & nm & " already exists and is not a blotter page written by this workbook. Rename or remove it, then run again."
    End If
    Set ws = ThisWorkbook.Worksheets.Add(After:=afterWs)
    ws.Name = nm
    Set AddBlotterPage = ws
End Function

' Deletes every BLOTTER_<n> page written by an earlier run. A sheet with that
' name is only deleted when its A1 says DEALING RECORD, so a sheet someone
' added by hand under a similar name is left alone.
Private Sub DeleteOverflowBlotters()
    Dim i As Long
    Dim ws As Worksheet
    Dim prefix As String
    Dim prevAlerts As Boolean
    prefix = UCase$(SH_BLOTTER & "_")
    prevAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1        ' backwards, because deleting shifts the index
        Set ws = ThisWorkbook.Worksheets(i)
        If Len(ws.Name) > Len(prefix) Then
            If UCase$(Left$(ws.Name, Len(prefix))) = prefix Then
                If AllDigits(Mid$(ws.Name, Len(prefix) + 1)) Then
                    If UCase$(CellText(ws.Cells(1, 1))) = "DEALING RECORD" Then
                        If ThisWorkbook.Worksheets.Count > 1 Then ws.Delete
                    End If
                End If
            End If
        End If
    Next i
    Application.DisplayAlerts = prevAlerts
End Sub

' One blotter block, rows r .. r+10, then a blank row. r is advanced past the block.
Private Sub WriteBlotterBlock(ByVal ws As Worksheet, ByRef r As Long, ByRef deals As Variant, ByVal k As Long, _
                              ByVal localCcy As String, ByVal perspective As String, ByVal cptyName As String, ByVal dealerLbl As String)
    Dim buyCcy As String, sellCcy As String, contNo As String, tmpS As String
    Dim buyAmt As Double, sellAmt As Double, margin As Double, tmpD As Double

    margin = CDbl(deals(k, D_MARGIN))
    ' what changes hands: in a BANK SELL the customer buys FCY and pays IDR
    If CStr(deals(k, D_CUSTBUYS)) = CStr(deals(k, D_FCY)) Then
        buyCcy = CStr(deals(k, D_FCY)): buyAmt = CDbl(deals(k, D_FCYAMT))
        sellCcy = localCcy: sellAmt = CDbl(deals(k, D_IDR))
    Else
        buyCcy = localCcy: buyAmt = CDbl(deals(k, D_IDR))
        sellCcy = CStr(deals(k, D_FCY)): sellAmt = CDbl(deals(k, D_FCYAMT))
    End If
    If perspective = "BANK" Then
        ' swap: what the customer buys, the bank sells
        tmpS = buyCcy: buyCcy = sellCcy: sellCcy = tmpS
        tmpD = buyAmt: buyAmt = sellAmt: sellAmt = tmpD
    End If
    contNo = CStr(deals(k, D_TYPED))
    If Len(contNo) = 0 Then contNo = "(FOX No)"
    ws.Cells(r, 1).NumberFormat = "@"
    ws.Cells(r, 1).Value = contNo
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 3).NumberFormat = "@"
    ws.Cells(r, 3).Value = CStr(deals(k, D_KEY))
    ws.Cells(r, 3).Font.Color = RGB(150, 150, 150)
    ws.Cells(r, 3).Font.Size = 8
    r = r + 1
    ws.Cells(r, 1).Value = "cust": ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = cptyName: r = r + 1
    ws.Cells(r, 1).Value = "dealer": ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = dealerLbl: r = r + 1
    ws.Cells(r, 1).Value = "amt buy": ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = buyCcy & " " & Format$(buyAmt, IIf(UCase$(buyCcy) = localCcy, "#,##0", "#,##0.00")): r = r + 1
    ws.Cells(r, 1).Value = "amt sell": ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = sellCcy & " " & Format$(sellAmt, IIf(UCase$(sellCcy) = localCcy, "#,##0", "#,##0.00")): r = r + 1
    ws.Cells(r, 1).Value = "rate": ws.Cells(r, 2).NumberFormat = "#,##0.00": ws.Cells(r, 2).Value = deals(k, D_APPRATE): r = r + 1
    ws.Cells(r, 1).Value = "sp": ws.Cells(r, 2).NumberFormat = "0.0#": ws.Cells(r, 2).Value = margin: r = r + 1
    ws.Cells(r, 1).Value = "value": ws.Cells(r, 2).NumberFormat = "dd/mm/yyyy": ws.Cells(r, 2).Value = deals(k, D_DATE): r = r + 1
    ws.Cells(r, 1).Value = "time": r = r + 1
    ws.Cells(r, 1).Value = "LHBU": r = r + 1
    ws.Cells(r, 1).Value = "check": ws.Cells(r, 2).NumberFormat = "#,##0.00": ws.Cells(r, 2).Value = deals(k, D_BASE): r = r + 1
    r = r + 1
End Sub

' ---------------------------------------------------------------------
' REVAL: matches FOX rows to the expected deals and writes the result,
' the completeness block and the LOG.
' ---------------------------------------------------------------------
Public Sub WriteReval(ByRef deals As Variant, ByVal nd As Long, ByRef fox As Variant, ByVal m As Long, ByVal j2File As String, ByVal foxFile As String)
    Dim ws As Worksheet
    Dim j2Dates As clsDict
    Dim eligible() As Boolean
    Dim assigned() As Long, usedBy() As Long
    Dim k As Long, j As Long, r As Long, nOut As Long, nExtra As Long, nOtherDates As Long, nOtherCpty As Long
    Dim bestDiff As Double, diff As Double
    Dim bestK As Long, bestJ As Long
    Dim out As Variant
    Dim tolIDR As Double, tolFCY As Double, tolRate As Double
    Dim checks As String, typed As String, warn As String
    Dim expectedParty As String
    Dim comp As clsDict, fcyKey As Variant, ca As Variant
    Dim i As Long
    Dim breaks As Long
    Dim dealDate As Date, foxBook As Date, foxVal As Date

    If nd < 1 Then Err.Raise ERR_BASE + 41, "WriteReval", "There are no expected deals. Run RunBeforeInput first."
    If m < 1 Then Err.Raise ERR_BASE + 42, "WriteReval", "There are no FOX rows to compare."

    tolIDR = CfgNum("TolIDR")
    tolFCY = CfgNum("TolFCY")
    tolRate = CfgNum("TolRate")
    expectedParty = ""
    For i = 1 To gStaticCount
        If UCase$(CStr(gStatic(i, 1))) = "PARTY" Then expectedParty = UCase$(CStr(gStatic(i, 2)))
    Next i

    ' J2 booking dates
    Set j2Dates = NewDict()
    For k = 1 To nd
        j2Dates.Item(DateKey(CDate(deals(k, D_DATE)))) = True
    Next k

    ' eligible FOX rows: counterparty, booking date within the J2 dates, usable amounts
    ReDim eligible(1 To m)
    ReDim usedBy(1 To m)
    nOtherDates = 0
    nOtherCpty = 0
    For j = 1 To m
        eligible(j) = False
        usedBy(j) = 0
        If CStr(fox(j, F_ISCPTY)) = "Y" Then
            If Not TryParseDateAny(fox(j, F_BOOK), "DMY", foxBook) Then
                nOtherDates = nOtherDates + 1
                fox(j, F_INDATES) = "N"
            ElseIf j2Dates.Exists(DateKey(foxBook)) Then
                fox(j, F_INDATES) = "Y"
                If Len(CStr(fox(j, F_FCY))) > 0 And Not IsEmpty(fox(j, F_IDR)) Then eligible(j) = True
            Else
                nOtherDates = nOtherDates + 1
                fox(j, F_INDATES) = "N"
            End If
        Else
            nOtherCpty = nOtherCpty + 1
            fox(j, F_INDATES) = ""
        End If
    Next j

    ' greedy assignment: repeatedly take the closest IDR amount among rows with the same date, FCY and compatible direction
    ReDim assigned(1 To nd)
    For k = 1 To nd
        assigned(k) = 0
    Next k
    Do
        bestK = 0: bestJ = 0: bestDiff = 0
        For k = 1 To nd
            If assigned(k) = 0 Then
                dealDate = CDate(deals(k, D_DATE))
                For j = 1 To m
                    If eligible(j) And usedBy(j) = 0 Then
                        If DateKey(CDate(fox(j, F_BOOK))) = DateKey(dealDate) And CStr(fox(j, F_FCY)) = CStr(deals(k, D_FCY)) Then
                            If Len(CStr(fox(j, F_DIR))) = 0 Or CStr(fox(j, F_DIR)) = CStr(deals(k, D_ACTION)) Then
                                diff = Abs(CDbl(fox(j, F_IDR)) - CDbl(deals(k, D_IDR)))
                                If bestK = 0 Or diff < bestDiff Then
                                    bestDiff = diff: bestK = k: bestJ = j
                                End If
                            End If
                        End If
                    End If
                Next j
            End If
        Next k
        If bestK = 0 Then Exit Do
        assigned(bestK) = bestJ
        usedBy(bestJ) = bestK
    Loop

    nExtra = 0
    For j = 1 To m
        If eligible(j) And usedBy(j) = 0 Then nExtra = nExtra + 1
    Next j
    nOut = nd + nExtra
    ReDim out(1 To nOut, 1 To R_COLS)

    For k = 1 To nd
        out(k, R_DATE) = deals(k, D_DATE)
        out(k, R_FCY) = deals(k, D_FCY)
        out(k, R_DIR) = deals(k, D_ACTION)
        out(k, R_J2ROWS) = deals(k, D_ROWS)
        out(k, R_J2IDR) = deals(k, D_IDR)
        out(k, R_J2FCY) = deals(k, D_FCYAMT)
        out(k, R_EXPRATE) = deals(k, D_APPRATE)
        out(k, R_TYPED) = deals(k, D_TYPED)
        out(k, R_MARGIN) = deals(k, D_MARGINIDR)
        checks = ""
        warn = ""
        j = assigned(k)
        If j = 0 Then
            out(k, R_STATUS) = "MISSING IN FOX"
        Else
            out(k, R_FOXCONT) = fox(j, F_CONTNO)
            out(k, R_FOXIDR) = fox(j, F_IDR)
            out(k, R_FOXFCY) = fox(j, F_FCYAMT)
            out(k, R_FOXRATE) = fox(j, F_RATE)
            out(k, R_FOXVAL) = fox(j, F_VAL)
            out(k, R_DIDR) = CDbl(fox(j, F_IDR)) - CDbl(deals(k, D_IDR))
            If Abs(CDbl(out(k, R_DIDR))) > tolIDR Then AppendFlag checks, "IDR AMOUNT"
            If IsEmpty(fox(j, F_FCYAMT)) Then
                AppendFlag checks, "FCY AMOUNT"
            Else
                out(k, R_DFCYJ2) = CDbl(fox(j, F_FCYAMT)) - CDbl(deals(k, D_FCYAMT))
                out(k, R_DFCYIMP) = CDbl(fox(j, F_FCYAMT)) - CDbl(deals(k, D_IMPLIED))
                If Abs(CDbl(out(k, R_DFCYJ2))) > tolFCY And Abs(CDbl(out(k, R_DFCYIMP))) > tolFCY Then AppendFlag checks, "FCY AMOUNT"
            End If
            If IsEmpty(fox(j, F_RATE)) Then
                AppendFlag checks, "RATE"
            Else
                out(k, R_DRATE) = CDbl(fox(j, F_RATE)) - CDbl(deals(k, D_APPRATE))
                If Abs(CDbl(out(k, R_DRATE))) > tolRate Then AppendFlag checks, "RATE"
            End If
            If Not TryParseDateAny(fox(j, F_VAL), "DMY", foxVal) Then
                AppendFlag checks, "VALUE DATE"
            Else
                out(k, R_DVAL) = CLng(Int(CDbl(foxVal))) - CLng(Int(CDbl(CDate(deals(k, D_DATE)))))
                If CLng(out(k, R_DVAL)) <> 0 Then AppendFlag checks, "VALUE DATE"
            End If
            If Len(CStr(fox(j, F_DIR))) > 0 Then
                If CStr(fox(j, F_DIR)) <> CStr(deals(k, D_ACTION)) Then AppendFlag checks, "SIDE"
            End If
            If Len(expectedParty) > 0 And Len(CStr(fox(j, F_PARTY))) > 0 Then
                If CStr(fox(j, F_PARTY)) <> expectedParty Then AppendFlag checks, "PARTY CODE"
            End If
            typed = Replace(UCase$(Trim$(CStr(deals(k, D_TYPED)))), " ", "")
            If Len(typed) = 0 Then
                warn = "Cont.No not typed on INPUT_CARD"
            ElseIf typed <> Replace(UCase$(CStr(fox(j, F_CONTNO))), " ", "") Then
                AppendFlag checks, "CONT.NO TYPED"
            End If
            If Len(CStr(fox(j, F_FLAGS))) > 0 Then
                If Len(warn) > 0 Then warn = warn & "; "
                warn = warn & "FOX row flags: " & CStr(fox(j, F_FLAGS))
            End If
            out(k, R_STATUS) = IIf(Len(checks) > 0, "BREAK", "OK")
        End If
        out(k, R_CHECKS) = checks
        out(k, R_WARN) = warn
    Next k

    r = nd
    For j = 1 To m
        If eligible(j) And usedBy(j) = 0 Then
            r = r + 1
            out(r, R_DATE) = fox(j, F_BOOK)
            out(r, R_FCY) = fox(j, F_FCY)
            out(r, R_DIR) = IIf(Len(CStr(fox(j, F_DIR))) > 0, CStr(fox(j, F_DIR)), "?")
            out(r, R_STATUS) = "EXTRA IN FOX"
            out(r, R_CHECKS) = ""
            out(r, R_J2ROWS) = 0&
            out(r, R_FOXCONT) = fox(j, F_CONTNO)
            out(r, R_FOXIDR) = fox(j, F_IDR)
            out(r, R_FOXFCY) = fox(j, F_FCYAMT)
            out(r, R_FOXRATE) = fox(j, F_RATE)
            out(r, R_FOXVAL) = fox(j, F_VAL)
            out(r, R_WARN) = "No J2 aggregate for this date / currency / side"
        End If
    Next j

    ' write REVAL
    Set ws = GetSheet(SH_REVAL)
    ClearBelow ws, HDR_ROW + 1
    ws.Range(ws.Cells(HDR_ROW + 1, R_FOXCONT), ws.Cells(HDR_ROW + nOut, R_TYPED)).NumberFormat = "@"
    ws.Range(ws.Cells(HDR_ROW + 1, 1), ws.Cells(HDR_ROW + nOut, R_COLS)).Value = out
    FormatRevalRows ws, HDR_ROW + 1, nOut, 0
    breaks = 0
    For r = 1 To nOut
        If CStr(out(r, R_STATUS)) <> "OK" Then breaks = breaks + 1
    Next r

    ' completeness per currency
    Set comp = NewDict()
    For k = 1 To nd
        If Not comp.Exists(CStr(deals(k, D_FCY))) Then comp.Item(CStr(deals(k, D_FCY))) = Array(0#, 0#, 0#, 0#)
        ca = comp.Item(CStr(deals(k, D_FCY)))
        ca(0) = CDbl(ca(0)) + CDbl(deals(k, D_IDR))
        ca(1) = CDbl(ca(1)) + CDbl(deals(k, D_FCYAMT))
        comp.Item(CStr(deals(k, D_FCY))) = ca
    Next k
    For j = 1 To m
        If eligible(j) Then
            If Not comp.Exists(CStr(fox(j, F_FCY))) Then comp.Item(CStr(fox(j, F_FCY))) = Array(0#, 0#, 0#, 0#)
            ca = comp.Item(CStr(fox(j, F_FCY)))
            ca(2) = CDbl(ca(2)) + CDbl(fox(j, F_IDR))
            If Not IsEmpty(fox(j, F_FCYAMT)) Then ca(3) = CDbl(ca(3)) + CDbl(fox(j, F_FCYAMT))
            comp.Item(CStr(fox(j, F_FCY))) = ca
        End If
    Next j
    r = HDR_ROW + nOut + 2
    ws.Cells(r, 1).Value = "Completeness per currency (" & CfgOr("CounterpartyName", "counterparty") & " rows on the J2 booking dates; " & nOtherDates & " FOX rows on other dates and " & nOtherCpty & " rows of other counterparties ignored)"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ws.Cells(r, 1).Value = "FCY": ws.Cells(r, 2).Value = "J2 IDR": ws.Cells(r, 3).Value = "FOX IDR": ws.Cells(r, 4).Value = "Diff IDR"
    ws.Cells(r, 5).Value = "J2 FCY": ws.Cells(r, 6).Value = "FOX FCY": ws.Cells(r, 7).Value = "Diff FCY": ws.Cells(r, 8).Value = "Status"
    FormatHeader ws, r, 8
    For Each fcyKey In comp.Keys
        r = r + 1
        ca = comp.Item(CStr(fcyKey))
        ws.Cells(r, 1).Value = CStr(fcyKey)
        ws.Cells(r, 2).Value = CDbl(ca(0)): ws.Cells(r, 3).Value = CDbl(ca(2)): ws.Cells(r, 4).Value = CDbl(ca(2)) - CDbl(ca(0))
        ws.Cells(r, 5).Value = CDbl(ca(1)): ws.Cells(r, 6).Value = CDbl(ca(3)): ws.Cells(r, 7).Value = CDbl(ca(3)) - CDbl(ca(1))
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).NumberFormat = "#,##0.00"
        If Abs(CDbl(ca(2)) - CDbl(ca(0))) <= tolIDR Then
            ws.Cells(r, 8).Value = "OK"
            ws.Cells(r, 8).Interior.Color = RGB(226, 239, 218)
        Else
            ws.Cells(r, 8).Value = "BREAK"
            ws.Cells(r, 8).Interior.Color = RGB(255, 199, 206)
        End If
    Next fcyKey
    ws.Cells(2, 1).Value = "J2 file: " & j2File & "  |  FOX file: " & foxFile & "  |  run " & Format$(Now, "dd/mm/yyyy hh:nn") & "  |  " & nOut & " lines, " & breaks & " not OK"

    AppendLog out, nOut, j2File, foxFile
End Sub

Private Sub FormatRevalRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal n As Long, ByVal colOffset As Long)
    Dim r As Long
    Dim st As String
    If n < 1 Then Exit Sub
    With ws
        .Range(.Cells(firstRow, colOffset + R_DATE), .Cells(firstRow + n - 1, colOffset + R_DATE)).NumberFormat = "dd/mm/yyyy"
        .Range(.Cells(firstRow, colOffset + R_J2IDR), .Cells(firstRow + n - 1, colOffset + R_J2IDR)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, colOffset + R_J2FCY), .Cells(firstRow + n - 1, colOffset + R_J2FCY)).NumberFormat = "#,##0.00"
        .Range(.Cells(firstRow, colOffset + R_EXPRATE), .Cells(firstRow + n - 1, colOffset + R_EXPRATE)).NumberFormat = "#,##0.00"
        .Range(.Cells(firstRow, colOffset + R_FOXIDR), .Cells(firstRow + n - 1, colOffset + R_FOXIDR)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, colOffset + R_FOXFCY), .Cells(firstRow + n - 1, colOffset + R_FOXRATE)).NumberFormat = "#,##0.00"
        .Range(.Cells(firstRow, colOffset + R_FOXVAL), .Cells(firstRow + n - 1, colOffset + R_FOXVAL)).NumberFormat = "dd/mm/yyyy"
        .Range(.Cells(firstRow, colOffset + R_DIDR), .Cells(firstRow + n - 1, colOffset + R_DIDR)).NumberFormat = "#,##0;-#,##0;0"
        .Range(.Cells(firstRow, colOffset + R_DFCYJ2), .Cells(firstRow + n - 1, colOffset + R_DRATE)).NumberFormat = "#,##0.00;-#,##0.00;0.00"
        .Range(.Cells(firstRow, colOffset + R_DVAL), .Cells(firstRow + n - 1, colOffset + R_DVAL)).NumberFormat = "0"
        .Range(.Cells(firstRow, colOffset + R_MARGIN), .Cells(firstRow + n - 1, colOffset + R_MARGIN)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, colOffset + 1), .Cells(firstRow + n - 1, colOffset + R_COLS)).Borders.LineStyle = xlContinuous
        For r = firstRow To firstRow + n - 1
            st = CellText(.Cells(r, colOffset + R_STATUS))
            Select Case st
                Case "OK": .Cells(r, colOffset + R_STATUS).Interior.Color = RGB(226, 239, 218)
                Case "BREAK": .Cells(r, colOffset + R_STATUS).Interior.Color = RGB(255, 199, 206)
                Case Else: .Cells(r, colOffset + R_STATUS).Interior.Color = RGB(255, 235, 156)
            End Select
        Next r
    End With
End Sub

' LOG: appends the REVAL lines with the run time and the file names. Never cleared.
Private Sub AppendLog(ByRef out As Variant, ByVal nOut As Long, ByVal j2File As String, ByVal foxFile As String)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, c As Long
    Dim logArr As Variant
    Dim runTime As Date
    If nOut < 1 Then Exit Sub
    Set ws = GetSheet(SH_LOG)
    lastRow = LastRowIn(ws, 1)        ' column A (run time) is filled on every log line
    If lastRow < HDR_ROW Then lastRow = HDR_ROW
    runTime = Now
    ReDim logArr(1 To nOut, 1 To R_COLS + 3)
    For r = 1 To nOut
        logArr(r, 1) = runTime
        logArr(r, 2) = j2File
        logArr(r, 3) = foxFile
        For c = 1 To R_COLS
            logArr(r, c + 3) = out(r, c)
        Next c
    Next r
    ws.Range(ws.Cells(lastRow + 1, 3 + R_FOXCONT), ws.Cells(lastRow + nOut, 3 + R_TYPED)).NumberFormat = "@"
    ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + nOut, R_COLS + 3)).Value = logArr
    ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + nOut, 1)).NumberFormat = "dd/mm/yyyy hh:mm"
    FormatRevalRows ws, lastRow + 1, nOut, 3
End Sub

' Writes the "In J2 dates" column of FOX_RAW after the reval has decided it.
Public Sub UpdateFoxInDates(ByRef fox As Variant, ByVal m As Long)
    Dim ws As Worksheet
    Dim j As Long
    Dim col As Variant
    If m < 1 Then Exit Sub
    Set ws = GetSheet(SH_FOXRAW)
    ReDim col(1 To m, 1 To 1)
    For j = 1 To m
        col(j, 1) = fox(j, F_INDATES)
    Next j
    ws.Range(ws.Cells(HDR_ROW + 1, F_INDATES), ws.Cells(HDR_ROW + m, F_INDATES)).Value = col
End Sub
