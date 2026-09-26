Attribute VB_Name = "modFC_Parse"
Option Explicit
' =====================================================================
' FOX_Check  |  modFC_Parse
' Text file reading, CSV splitting, number / date / time parsing.
' Every parser returns True/False instead of raising, so a bad value
' becomes a flag on the row rather than a crash.
' Cross-platform: one code path for Windows and Mac (no ADODB).
' =====================================================================

' Reads a whole text file: binary read, then UTF-8 decoding (with or
' without BOM). UTF-16 files with a BOM are decoded too. Bytes that are
' not valid UTF-8 are kept as single characters (Windows-1252 for
' 128..159, Latin-1 otherwise), so legacy files still read. The file is
' opened shared, so a CSV that is also open in Excel can be read. Raises
' a clear error when the file cannot be read (the handle is always closed).
' Windows only: when the Open statement cannot use the path (characters
' outside the system code page), ADODB reads the bytes instead.
Public Function ReadTextFile(ByVal path As String) As String
    Dim f As Integer
    Dim b() As Byte
    Dim n As Long
    Dim errNo As Long, errDesc As String
    f = 0
    n = 0
    GrantMacAccess path
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Read Shared As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, , b
    End If
    Close #f
    f = 0
    On Error GoTo 0
    If n > 0 Then ReadTextFile = BytesToText(b, n)
    Exit Function
Fail:
    errNo = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If f <> 0 Then Close #f
    f = 0
    On Error GoTo 0
    #If Not Mac Then
        If ReadBytesAdodb(path, b, n) Then
            If n > 0 Then ReadTextFile = BytesToText(b, n)
            Exit Function
        End If
    #End If
    Err.Raise errNo, "ReadTextFile", "Could not read the file " & path & ": " & errDesc
End Function

#If Not Mac Then
' Windows fallback: reads all bytes of a file through ADODB (accepts any Unicode path). False when unavailable.
Private Function ReadBytesAdodb(ByVal path As String, ByRef b() As Byte, ByRef n As Long) As Boolean
    Dim stm As Object
    On Error GoTo Nope
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1                       ' adTypeBinary
    stm.Open
    stm.LoadFromFile path
    n = CLng(stm.Size)
    If n > 0 Then b = stm.Read
    stm.Close
    Set stm = Nothing
    ReadBytesAdodb = True
    Exit Function
Nope:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    Set stm = Nothing
    n = 0
    ReadBytesAdodb = False
End Function
#End If

' Decodes a byte array (UTF-8 with or without BOM, or UTF-16 with BOM) into a VBA string.
Private Function BytesToText(ByRef b() As Byte, ByVal n As Long) As String
    Dim i As Long, pos As Long, cp As Long, extra As Long, k As Long, lead As Long
    Dim buf As String
    Dim ok As Boolean
    If n <= 0 Then Exit Function
    If n >= 2 Then
        If b(0) = 255 And b(1) = 254 Then
            BytesToText = Utf16ToText(b, 2, n, False)
            Exit Function
        End If
        If b(0) = 254 And b(1) = 255 Then
            BytesToText = Utf16ToText(b, 2, n, True)
            Exit Function
        End If
    End If
    i = 0
    If n >= 3 Then
        If b(0) = 239 And b(1) = 187 And b(2) = 191 Then i = 3
    End If
    buf = String$(n, " ")
    pos = 0
    Do While i < n
        lead = b(i)
        ok = True
        extra = 0
        cp = lead
        If lead < 128 Then
            extra = 0
        ElseIf lead >= 194 And lead <= 223 Then
            cp = lead - 192
            extra = 1
        ElseIf lead >= 224 And lead <= 239 Then
            cp = lead - 224
            extra = 2
        ElseIf lead >= 240 And lead <= 244 Then
            cp = lead - 240
            extra = 3
        Else
            ok = False
        End If
        If ok And extra > 0 Then
            If i + extra > n - 1 Then
                ok = False
            Else
                For k = 1 To extra
                    If b(i + k) < 128 Or b(i + k) > 191 Then
                        ok = False
                        Exit For
                    End If
                    cp = cp * 64 + (CLng(b(i + k)) - 128)
                Next k
            End If
        End If
        If Not ok Then
            pos = pos + 1
            Mid$(buf, pos, 1) = ChrW$(ByteToUnicode(lead))
            i = i + 1
        ElseIf cp < 65536 Then
            pos = pos + 1
            Mid$(buf, pos, 1) = ChrW$(cp)
            i = i + 1 + extra
        Else
            cp = cp - 65536
            pos = pos + 1
            Mid$(buf, pos, 1) = ChrW$(55296 + (cp \ 1024))
            pos = pos + 1
            Mid$(buf, pos, 1) = ChrW$(56320 + (cp Mod 1024))
            i = i + 1 + extra
        End If
    Loop
    BytesToText = Left$(buf, pos)
End Function

' Unicode code point of a byte that is not part of a valid UTF-8 sequence: Windows-1252 for 128..159, Latin-1 otherwise.
Private Function ByteToUnicode(ByVal b As Long) As Long
    Select Case b
        Case 128: ByteToUnicode = 8364
        Case 130: ByteToUnicode = 8218
        Case 131: ByteToUnicode = 402
        Case 132: ByteToUnicode = 8222
        Case 133: ByteToUnicode = 8230
        Case 134: ByteToUnicode = 8224
        Case 135: ByteToUnicode = 8225
        Case 136: ByteToUnicode = 710
        Case 137: ByteToUnicode = 8240
        Case 138: ByteToUnicode = 352
        Case 139: ByteToUnicode = 8249
        Case 140: ByteToUnicode = 338
        Case 142: ByteToUnicode = 381
        Case 145: ByteToUnicode = 8216
        Case 146: ByteToUnicode = 8217
        Case 147: ByteToUnicode = 8220
        Case 148: ByteToUnicode = 8221
        Case 149: ByteToUnicode = 8226
        Case 150: ByteToUnicode = 8211
        Case 151: ByteToUnicode = 8212
        Case 152: ByteToUnicode = 732
        Case 153: ByteToUnicode = 8482
        Case 154: ByteToUnicode = 353
        Case 155: ByteToUnicode = 8250
        Case 156: ByteToUnicode = 339
        Case 158: ByteToUnicode = 382
        Case 159: ByteToUnicode = 376
        Case Else: ByteToUnicode = b
    End Select
End Function

' UTF-16 (little or big endian) bytes from position startAt to a string.
Private Function Utf16ToText(ByRef b() As Byte, ByVal startAt As Long, ByVal n As Long, ByVal bigEndian As Boolean) As String
    Dim i As Long, pos As Long, units As Long
    Dim buf As String
    units = (n - startAt) \ 2
    If units <= 0 Then Exit Function
    buf = String$(units, " ")
    pos = 0
    For i = startAt To startAt + 2 * units - 2 Step 2
        pos = pos + 1
        If bigEndian Then
            Mid$(buf, pos, 1) = ChrW$(CLng(b(i)) * 256 + CLng(b(i + 1)))
        Else
            Mid$(buf, pos, 1) = ChrW$(CLng(b(i + 1)) * 256 + CLng(b(i)))
        End If
    Next i
    Utf16ToText = buf
End Function

' Splits text into lines whatever the line ending (CRLF, LF or CR).
Public Function SplitLines(ByVal txt As String) As Variant
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    SplitLines = Split(txt, vbLf)
End Function

' Splits one CSV line into a 0-based array of fields. Handles quoted fields and doubled quotes.
Public Function ParseCsvLine(ByVal lineText As String, ByVal delim As String) As Variant
    Dim fields() As String
    Dim n As Long, i As Long, l As Long
    Dim ch As String, cur As String
    Dim inQ As Boolean
    If Len(delim) = 0 Then delim = ","
    delim = Left$(delim, 1)
    ReDim fields(0 To 0)
    n = 0
    l = Len(lineText)
    i = 1
    Do While i <= l
        ch = Mid$(lineText, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(lineText, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            If ch = """" Then
                inQ = True
            ElseIf ch = delim Then
                ReDim Preserve fields(0 To n)
                fields(n) = cur
                n = n + 1
                cur = ""
            Else
                cur = cur & ch
            End If
        End If
        i = i + 1
    Loop
    ReDim Preserve fields(0 To n)
    fields(n) = cur
    ParseCsvLine = fields
End Function

' Field i of a 0-based array, blank when the index is out of range.
Public Function FieldAt(ByRef fields As Variant, ByVal idx As Long) As String
    If idx < 0 Then Exit Function
    If Not IsArray(fields) Then Exit Function
    If idx < LBound(fields) Or idx > UBound(fields) Then Exit Function
    FieldAt = Trim$(CStr(fields(idx)))
End Function

Public Function AllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789", Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    AllDigits = True
End Function

' Number from text using the CONFIG separators. Accepts (123) and 123- as negative. Locale independent (uses Val).
Public Function TryParseNumber(ByVal s As String, ByRef v As Double) As Boolean
    Dim t As String, dec As String, thou As String, ch As String
    Dim neg As Boolean
    Dim i As Long, dots As Long
    dec = "."
    thou = ","
    If Not gCfg Is Nothing Then
        If gCfg.Exists("DecimalSeparator") Then dec = CStr(gCfg.Item("DecimalSeparator"))
        If gCfg.Exists("ThousandsSeparator") Then thou = CStr(gCfg.Item("ThousandsSeparator"))
    End If
    If Len(dec) = 0 Then dec = "."
    t = Trim$(s)
    If Len(t) = 0 Then Exit Function
    If Len(t) >= 2 Then
        If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then
            neg = True
            t = Trim$(Mid$(t, 2, Len(t) - 2))
        End If
    End If
    If Len(t) >= 2 Then
        If Right$(t, 1) = "-" Then
            neg = Not neg
            t = Trim$(Left$(t, Len(t) - 1))
        End If
    End If
    If Len(thou) > 0 Then t = Replace(t, thou, "")
    t = Replace(t, " ", "")
    t = Replace(t, ChrW$(160), "")
    If dec <> "." Then t = Replace(t, dec, ".")
    If Len(t) = 0 Then Exit Function
    dots = 0
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If InStr("0123456789.-+", ch) = 0 Then Exit Function
        If ch = "." Then dots = dots + 1
        If (ch = "-" Or ch = "+") And i > 1 Then Exit Function
    Next i
    If dots > 1 Then Exit Function
    If Not AllDigits(Replace(Replace(Replace(t, ".", ""), "-", ""), "+", "")) Then Exit Function
    v = Val(t)
    If neg Then v = -v
    TryParseNumber = True
End Function

' Number from a cell value: real numbers as they are, text through TryParseNumber, errors and blanks rejected.
Public Function TryNumFromVariant(ByVal v As Variant, ByRef d As Double) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    Select Case VarType(v)
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal, vbByte
            d = CDbl(v)
            TryNumFromVariant = True
        Case vbString
            TryNumFromVariant = TryParseNumber(CStr(v), d)
        Case Else
            TryNumFromVariant = False
    End Select
End Function

' DateSerial that refuses invalid combinations instead of rolling over (31/02 becomes an error, not 3 March).
Public Function TrySafeDate(ByVal y As Long, ByVal m As Long, ByVal d As Long, ByRef result As Date) As Boolean
    Dim t As Date
    If y < 1900 Or y > 2200 Then Exit Function
    If m < 1 Or m > 12 Then Exit Function
    If d < 1 Or d > 31 Then Exit Function
    t = DateSerial(y, m, d)
    If Year(t) <> y Or Month(t) <> m Or Day(t) <> d Then Exit Function
    result = t
    TrySafeDate = True
End Function

' Date from text such as 2026-09-24, 9/24/2026, 24.09.2026 or 20260924 with the given order (YMD, DMY, MDY).
' A 5-digit Excel serial number as text (for example 46123) is accepted too.
Public Function TryParseDateText(ByVal s As String, ByVal order As String, ByRef d As Date) As Boolean
    Dim t As String, sep As String, o As String
    Dim p As Variant
    Dim y As Long, m As Long, dd As Long
    t = Trim$(s)
    If Len(t) < 5 Then Exit Function
    o = UCase$(Trim$(order))
    If AllDigits(t) Then
        If Len(t) = 8 Then
            ' eight digits: the configured order first (24092026 in a DMY file), then YYYYMMDD, which is what
            ' most exports mean by an 8-digit date whatever the order of their slash-separated dates
            If o = "DMY" Then
                dd = CLng(Left$(t, 2)): m = CLng(Mid$(t, 3, 2)): y = CLng(Right$(t, 4))
            ElseIf o = "MDY" Then
                m = CLng(Left$(t, 2)): dd = CLng(Mid$(t, 3, 2)): y = CLng(Right$(t, 4))
            Else
                y = CLng(Left$(t, 4)): m = CLng(Mid$(t, 5, 2)): dd = CLng(Right$(t, 2))
            End If
            TryParseDateText = TrySafeDate(y, m, dd, d)
            If Not TryParseDateText Then
                y = CLng(Left$(t, 4)): m = CLng(Mid$(t, 5, 2)): dd = CLng(Right$(t, 2))
                TryParseDateText = TrySafeDate(y, m, dd, d)
            End If
        ElseIf Len(t) = 5 Then
            If CLng(t) >= 20000 And CLng(t) <= 80000 Then
                d = CDate(CLng(t))
                TryParseDateText = True
            End If
        End If
        Exit Function
    End If
    If Len(t) < 6 Then Exit Function
    If InStr(t, "/") > 0 Then
        sep = "/"
    ElseIf InStr(t, "-") > 0 Then
        sep = "-"
    ElseIf InStr(t, ".") > 0 Then
        sep = "."
    Else
        Exit Function
    End If
    p = Split(t, sep)
    If UBound(p) <> 2 Then Exit Function          ' exactly three parts; a fourth part means it is not a plain date
    If Not (AllDigits(Trim$(p(0))) And AllDigits(Trim$(p(1))) And AllDigits(Trim$(p(2)))) Then Exit Function
    If Len(Trim$(p(0))) > 4 Or Len(Trim$(p(1))) > 4 Or Len(Trim$(p(2))) > 4 Then Exit Function
    Select Case o
        Case "DMY"
            dd = CLng(p(0)): m = CLng(p(1)): y = CLng(p(2))
        Case "MDY"
            m = CLng(p(0)): dd = CLng(p(1)): y = CLng(p(2))
        Case Else   ' YMD
            y = CLng(p(0)): m = CLng(p(1)): dd = CLng(p(2))
    End Select
    If y < 100 Then y = y + 2000
    TryParseDateText = TrySafeDate(y, m, dd, d)
End Function

' Leading run of digits of a string ("30.123" -> "30", "30Z" -> "30", "abc" -> "").
Public Function LeadingDigits(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        If InStr("0123456789", Mid$(s, i, 1)) = 0 Then Exit For
    Next i
    LeadingDigits = Left$(s, i - 1)
End Function

' Time from text such as 15:00, 08:46:10, 15.00.01, 08:46:10.123, 10:15:30Z or 3:15 PM.
' A fraction or zone after the seconds is ignored; AM/PM adjusts the hour; anything else is rejected.
Public Function TryParseTimeText(ByVal s As String, ByRef hh As Long, ByRef mi As Long, ByRef ss As Long) As Boolean
    Dim t As String, s2 As String, s3 As String, rest As String, ampm As String, ch As String
    Dim p As Variant
    t = Trim$(s)
    If Len(t) = 0 Then Exit Function
    ampm = ""
    If Len(t) > 2 Then
        If UCase$(Right$(t, 2)) = "AM" Or UCase$(Right$(t, 2)) = "PM" Then
            ampm = UCase$(Right$(t, 2))
            t = Trim$(Left$(t, Len(t) - 2))
        End If
    End If
    If Len(t) = 0 Then Exit Function
    If InStr(t, ":") > 0 Then
        p = Split(t, ":")
    ElseIf InStr(t, ".") > 0 Then
        p = Split(t, ".")
    Else
        Exit Function
    End If
    If UBound(p) < 1 Then Exit Function
    If Not (AllDigits(Trim$(p(0))) And AllDigits(Trim$(p(1)))) Then Exit Function
    If Len(Trim$(p(0))) > 2 Or Len(Trim$(p(1))) > 2 Then Exit Function
    hh = CLng(p(0))
    mi = CLng(p(1))
    ss = 0
    If UBound(p) >= 2 Then
        s3 = Trim$(p(2))
        s2 = LeadingDigits(s3)
        If Len(s2) > 2 Then Exit Function
        If Len(s2) >= 1 Then ss = CLng(s2)
        rest = Trim$(Mid$(s3, Len(s2) + 1))
        If Len(rest) > 0 Then
            ch = UCase$(Left$(rest, 1))
            If ch <> "." And ch <> "," And ch <> "Z" And ch <> "+" And ch <> "-" Then Exit Function
        End If
    End If
    If Len(ampm) > 0 Then
        If hh < 1 Or hh > 12 Then Exit Function
        If ampm = "PM" And hh < 12 Then hh = hh + 12
        If ampm = "AM" And hh = 12 Then hh = 0
    End If
    If hh > 23 Or mi > 59 Or ss > 59 Then Exit Function
    TryParseTimeText = True
End Function

' J2 timestamp: the DB2 form YYYY-MM-DD-HH.MM.SS.ffffff first, then "date[ T]time" with the J2DateOrder setting.
Public Function TryParseTimestamp(ByVal s As String, ByRef d As Date) As Boolean
    Dim t As String, datePart As String, timePart As String
    Dim p As Long
    Dim hh As Long, mi As Long, ss As Long
    Dim dd As Date
    t = Trim$(s)
    If Len(t) < 8 Then Exit Function
    If Len(t) >= 19 Then
        If Mid$(t, 5, 1) = "-" And Mid$(t, 8, 1) = "-" And Mid$(t, 11, 1) = "-" And Mid$(t, 14, 1) = "." And Mid$(t, 17, 1) = "." Then
            If AllDigits(Mid$(t, 1, 4)) And AllDigits(Mid$(t, 6, 2)) And AllDigits(Mid$(t, 9, 2)) And _
               AllDigits(Mid$(t, 12, 2)) And AllDigits(Mid$(t, 15, 2)) And AllDigits(Mid$(t, 18, 2)) Then
                If TrySafeDate(CLng(Mid$(t, 1, 4)), CLng(Mid$(t, 6, 2)), CLng(Mid$(t, 9, 2)), dd) Then
                    hh = CLng(Mid$(t, 12, 2)): mi = CLng(Mid$(t, 15, 2)): ss = CLng(Mid$(t, 18, 2))
                    If hh <= 23 And mi <= 59 And ss <= 59 Then
                        d = dd + TimeSerial(hh, mi, ss)
                        TryParseTimestamp = True
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    p = InStr(t, " ")
    If p = 0 Then p = InStr(1, t, "T", vbBinaryCompare)
    If p > 0 Then
        datePart = Left$(t, p - 1)
        timePart = Mid$(t, p + 1)
    Else
        datePart = t
        timePart = ""
    End If
    If Not TryParseDateText(datePart, CfgOr("J2DateOrder", "YMD"), dd) Then Exit Function
    If Len(timePart) > 0 Then
        If Not TryParseTimeText(timePart, hh, mi, ss) Then Exit Function
        d = dd + TimeSerial(hh, mi, ss)
    Else
        d = dd
    End If
    TryParseTimestamp = True
End Function

' Date from any cell value: real dates as they are, serial numbers, or text with the given order.
Public Function TryParseDateAny(ByVal v As Variant, ByVal order As String, ByRef d As Date) As Boolean
    Dim s As String
    Dim p As Long
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            d = CDate(Int(CDbl(v)))
            TryParseDateAny = True
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbDecimal
            If CDbl(v) >= 20000 And CDbl(v) <= 80000 Then
                d = CDate(Int(CDbl(v)))
                TryParseDateAny = True
            ElseIf CDbl(v) >= 19000101 And CDbl(v) <= 22001231 And CDbl(v) = Int(CDbl(v)) Then
                ' a date exported as the number 20260924
                TryParseDateAny = TryParseDateText(CStr(CLng(v)), order, d)
            End If
        Case vbString
            s = Trim$(CStr(v))
            p = InStr(s, " ")
            If p > 0 Then s = Left$(s, p - 1)
            p = InStr(1, s, "T", vbBinaryCompare)
            If p > 0 Then s = Left$(s, p - 1)
            TryParseDateAny = TryParseDateText(s, order, d)
        Case Else
            TryParseDateAny = False
    End Select
End Function

' Round half away from zero (VBA's Round is banker's rounding). The tiny offset absorbs binary noise such as 2.675 * 100 = 267.49999.
Public Function RoundHalfUp(ByVal x As Double, ByVal decimals As Long) As Double
    Dim f As Double
    f = 10 ^ decimals
    If x >= 0 Then
        RoundHalfUp = Int(x * f + 0.5 + 0.000000001) / f
    Else
        RoundHalfUp = -Int(-x * f + 0.5 + 0.000000001) / f
    End If
End Function

Public Function NormText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    NormText = UCase$(Trim$(CStr(v)))
End Function

Public Sub AppendFlag(ByRef flags As String, ByVal flag As String)
    If Len(flags) = 0 Then
        flags = flag
    Else
        flags = flags & ", " & flag
    End If
End Sub

Public Function DateKey(ByVal d As Date) As String
    DateKey = Format$(d, "yyyy-mm-dd")
End Function
