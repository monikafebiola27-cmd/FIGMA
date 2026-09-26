Attribute VB_Name = "modFC_Main"
Option Explicit
' =====================================================================
' FOX_Check  |  modFC_Main
' Entry points: RunBeforeInput, RunAfterInput, InstallButtons, CheckSetup.
' Every entry point restores the Application settings on any error and
' shows the reason of the stop in a message box.
' Runs on Excel for Windows and Excel for Mac.
' =====================================================================

Private mPrevCalc As Long
Private mStateOn As Boolean

' ---------------------------------------------------------------------
' Step 1 of the day: J2 CSV -> J2_RAW, J2_CHECKS, INPUT_CARD, BLOTTER
' ---------------------------------------------------------------------
Public Sub RunBeforeInput()
    Dim path As String
    Dim n As Long, nd As Long
    Dim deals As Variant
    Dim msg As String
    Dim errNo As Long, errDesc As String, errSrc As String

    On Error GoTo Fail
    LoadConfig
    path = PickFile("Select the J2 Admin CSV export", "CSV files (*.csv),*.csv,Text files (*.txt),*.txt,All files (*.*),*.*")
    If Len(path) = 0 Then Exit Sub
    If Not FileExists(path) Then Err.Raise ERR_BASE + 30, "RunBeforeInput", "File not found: " & path

    AppState True
    n = LoadJ2(path)
    nd = AggregateFromJ2Raw(deals)
    WriteInputCard deals, nd, path
    WriteBlotter deals, nd
    AppState False

    SetStatusSafe "Last J2 file", path
    SetStatusSafe "Last J2 run", Format$(Now, "dd/mm/yyyy hh:nn")
    msg = "J2 loaded: " & n & " rows, " & nd & " deals on INPUT_CARD. Read J2_CHECKS first, then type from the cards."
    SetStatusSafe "Last message", msg
    ActivateSheet SH_CARD
    MsgBox msg, vbInformation, "FOX_Check"
    Exit Sub

Fail:
    errNo = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    errDesc = ErrLine(errNo, errDesc, errSrc)
    AppState False
    SetStatusSafe "Last message", "RunBeforeInput stopped: " & errDesc
    MsgBox "RunBeforeInput stopped." & vbCrLf & vbCrLf & errDesc, vbCritical, "FOX_Check"
End Sub

' ---------------------------------------------------------------------
' Step 2 of the day: FOX download -> FOX_RAW, REVAL, LOG
' ---------------------------------------------------------------------
Public Sub RunAfterInput()
    Dim path As String, j2File As String
    Dim nd As Long, m As Long
    Dim deals As Variant, fox As Variant
    Dim msg As String
    Dim ws As Worksheet
    Dim errNo As Long, errDesc As String, errSrc As String

    On Error GoTo Fail
    LoadConfig
    path = PickFile("Select the FOX download (transaction list)", "Excel and CSV files (*.xlsx;*.xls;*.xlsm;*.csv),*.xlsx;*.xls;*.xlsm;*.csv,All files (*.*),*.*")
    If Len(path) = 0 Then Exit Sub
    If Not FileExists(path) Then Err.Raise ERR_BASE + 30, "RunAfterInput", "File not found: " & path

    AppState True
    nd = AggregateFromJ2Raw(deals)          ' re-aggregates J2_RAW as loaded by RunBeforeInput
    ReadTypedContNos deals, nd
    m = LoadFox(path, fox)
    j2File = GetStatus("Last J2 file")
    WriteReval deals, nd, fox, m, j2File, path
    UpdateFoxInDates fox, m
    WriteBlotter deals, nd                  ' refreshes the blotter with the typed FOX numbers
    AppState False

    SetStatusSafe "Last FOX file", path
    SetStatusSafe "Last FOX run", Format$(Now, "dd/mm/yyyy hh:nn")
    Set ws = GetSheet(SH_REVAL)
    msg = "FOX loaded: " & m & " rows. " & CellText(ws.Cells(2, 1))
    SetStatusSafe "Last message", msg
    ActivateSheet SH_REVAL
    MsgBox msg, vbInformation, "FOX_Check"
    Exit Sub

Fail:
    errNo = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    errDesc = ErrLine(errNo, errDesc, errSrc)
    AppState False
    SetStatusSafe "Last message", "RunAfterInput stopped: " & errDesc
    MsgBox "RunAfterInput stopped." & vbCrLf & vbCrLf & errDesc, vbCritical, "FOX_Check"
End Sub

' ---------------------------------------------------------------------
' Adds the two buttons on CONTROL (run once after importing the modules).
' ---------------------------------------------------------------------
Public Sub InstallButtons()
    Dim ws As Worksheet
    Dim btn As Object
    Dim errNo As Long, errDesc As String, errSrc As String
    On Error GoTo Fail
    Set ws = GetSheet(SH_CONTROL)
    On Error Resume Next
    ws.Buttons.Delete
    On Error GoTo Fail
    ' unqualified macro names resolve in the workbook that owns the button and survive a rename of the file
    Set btn = ws.Buttons.Add(ws.Range("E5").Left, ws.Range("E5").Top, 170, 32)
    btn.OnAction = "RunBeforeInput"
    btn.Caption = "1. Run BEFORE input (J2 CSV)"
    btn.Name = "btnBefore"
    Set btn = ws.Buttons.Add(ws.Range("E8").Left, ws.Range("E8").Top, 170, 32)
    btn.OnAction = "RunAfterInput"
    btn.Caption = "2. Run AFTER input (FOX file)"
    btn.Name = "btnAfter"
    MsgBox "Buttons installed on CONTROL.", vbInformation, "FOX_Check"
    Exit Sub
Fail:
    errNo = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    errDesc = ErrLine(errNo, errDesc, errSrc)
    MsgBox "InstallButtons stopped." & vbCrLf & vbCrLf & errDesc, vbCritical, "FOX_Check"
End Sub

' ---------------------------------------------------------------------
' Checks that every sheet and every required setting is present and
' that CONFIG can be read. Run this first on a new laptop.
' ---------------------------------------------------------------------
Public Sub CheckSetup()
    Dim sheetNames As Variant, req As Variant
    Dim i As Long
    Dim missing As String, msg As String
    Dim errNo As Long, errDesc As String, errSrc As String
    On Error GoTo Fail
    sheetNames = Array(SH_CONTROL, SH_CONFIG, SH_J2RAW, SH_J2CHECKS, SH_CARD, SH_FOXRAW, SH_REVAL, SH_LOG, SH_BLOTTER)
    missing = ""
    For i = LBound(sheetNames) To UBound(sheetNames)
        If Not SheetExists(CStr(sheetNames(i))) Then missing = missing & vbCrLf & "  sheet " & CStr(sheetNames(i))
    Next i
    If Len(missing) > 0 Then
        MsgBox "Missing in " & ThisWorkbook.Name & ":" & missing & vbCrLf & vbCrLf & "Add the sheet(s) with exactly these names, then run CheckSetup again.", vbExclamation, "FOX_Check"
        Exit Sub
    End If
    LoadConfig
    req = Array("LocalCurrency", "CounterpartyName", "CutoffTime", "FoxHeaderMustContain", "TolIDR", "TolFCY", "TolRate")
    For i = LBound(req) To UBound(req)
        If Not CfgHas(CStr(req(i))) Then missing = missing & vbCrLf & "  setting " & CStr(req(i))
    Next i
    If Len(missing) > 0 Then
        MsgBox "CONFIG [SETTINGS] is missing or blank for:" & missing, vbExclamation, "FOX_Check"
        Exit Sub
    End If
    ' the time settings must parse
    msg = "CutoffTime = " & Format$(CfgTime("CutoffTime"), "hh:nn")
    If CfgHas("MarketOpenTime") Then msg = msg & ", MarketOpenTime = " & Format$(CfgTime("MarketOpenTime"), "hh:nn")
    msg = "Setup OK on " & PlatformName() & " (Excel " & Application.Version & ")." & vbCrLf & vbCrLf & _
          gCfg.Count & " settings, " & gJ2Hdr.Count & " J2 headers, " & gFoxHdr.Count & " FOX headers, " & _
          gDir.Count & " directions, " & gMargin.Count & " margin rows, " & gHol.Count & " holidays, " & _
          gStaticCount & " FOX static fields." & vbCrLf & msg
    MsgBox msg, vbInformation, "FOX_Check"
    Exit Sub
Fail:
    errNo = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    errDesc = ErrLine(errNo, errDesc, errSrc)
    MsgBox "CheckSetup stopped." & vbCrLf & vbCrLf & errDesc, vbCritical, "FOX_Check"
End Sub

' ---------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------

' One line for a message box from the Err values, which every handler copies into locals as its
' FIRST statement (a later On Error statement, even inside a called procedure, resets Err).
Private Function ErrLine(ByVal errNo As Long, ByVal errDesc As String, ByVal errSrc As String) As String
    Dim s As String
    s = errDesc
    If Len(s) = 0 Then s = "Error " & errNo
    If Len(errSrc) > 0 Then s = s & "  [" & errSrc & "]"
    ErrLine = s
End Function

Private Function PlatformName() As String
    #If Mac Then
        PlatformName = "Mac"
    #Else
        PlatformName = "Windows"
    #End If
End Function

' File picker for both platforms. Returns "" when the user cancels.
' Excel for Mac does not accept the Windows-style file filter, so it is
' asked without one; if the dialog cannot be shown at all, an AppleScript
' chooser is tried, and as a last resort the path can be typed.
Private Function PickFile(ByVal dlgTitle As String, ByVal fileFilter As String) As String
    Dim v As Variant
    Dim s As String
    v = Empty
    On Error Resume Next
    #If Mac Then
        v = Application.GetOpenFilename(Title:=dlgTitle)
        If Err.Number <> 0 Then
            Err.Clear
            v = Application.GetOpenFilename()
        End If
        If Err.Number <> 0 Then
            Err.Clear
            ' MacScript turns every AppleScript error into VBA error 5, so a Cancel (AppleScript error -128)
            ' is caught inside the script and returned as the text <ERR>-128
            v = MacScript("set p to """"" & vbCr & "try" & vbCr & _
                          "set p to POSIX path of (choose file with prompt """ & dlgTitle & """)" & vbCr & _
                          "on error number errNum" & vbCr & "set p to ""<ERR>"" & errNum" & vbCr & "end try" & vbCr & "p")
            If Err.Number <> 0 Then
                Err.Clear
                v = Empty                              ' MacScript itself is not available: ask for a typed path
            ElseIf VarType(v) = vbString Then
                If Left$(CStr(v), 5) = "<ERR>" Then
                    If CStr(v) = "<ERR>-128" Then
                        v = False                      ' Cancel
                    Else
                        v = Empty
                    End If
                End If
            End If
        End If
    #Else
        v = Application.GetOpenFilename(FileFilter:=fileFilter, Title:=dlgTitle)
        If Err.Number <> 0 Then
            Err.Clear
            v = Application.GetOpenFilename(Title:=dlgTitle)
            If Err.Number <> 0 Then
                Err.Clear
                v = Empty
            End If
        End If
    #End If
    On Error GoTo 0
    If VarType(v) = vbBoolean Then
        PickFile = ""                              ' Cancel
    ElseIf VarType(v) = vbString Then
        PickFile = Trim$(CStr(v))
    ElseIf IsEmpty(v) Then
        s = InputBox(dlgTitle & vbCrLf & vbCrLf & "The file dialog could not be opened on this computer. Type the full path of the file:", "FOX_Check")
        PickFile = Trim$(s)
    Else
        PickFile = ""
    End If
End Function

' Activates a sheet without ever raising (a hidden or protected sheet must not fail the run).
Private Sub ActivateSheet(ByVal sheetName As String)
    On Error Resume Next
    GetSheet(sheetName).Activate
    On Error GoTo 0
End Sub

' Speed settings on/off; always restored by the error handlers of the entry points.
Public Sub AppState(ByVal turnOn As Boolean)
    On Error Resume Next
    If turnOn Then
        If Not mStateOn Then mPrevCalc = Application.Calculation
        mStateOn = True
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.Calculation = xlCalculationManual
    Else
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        If mStateOn And (mPrevCalc = xlCalculationAutomatic Or mPrevCalc = xlCalculationSemiautomatic) Then
            Application.Calculation = mPrevCalc
        Else
            Application.Calculation = xlCalculationAutomatic
        End If
        mStateOn = False
    End If
    On Error GoTo 0
End Sub

' Writes a value next to a label in the run-status block of CONTROL (label found by text, never by row).
Public Sub SetStatus(ByVal label As String, ByVal value As String)
    Dim ws As Worksheet
    Dim r As Long
    Set ws = GetSheet(SH_CONTROL)
    For r = 1 To 30
        If StrComp(CellText(ws.Cells(r, 1)), label, vbTextCompare) = 0 Then
            ws.Cells(r, 2).Value = value
            Exit Sub
        End If
    Next r
End Sub

Private Sub SetStatusSafe(ByVal label As String, ByVal value As String)
    On Error Resume Next
    SetStatus label, value
    On Error GoTo 0
End Sub

' Value next to a label on CONTROL; "" when the label or the sheet is absent (never raises).
Public Function GetStatus(ByVal label As String) As String
    Dim ws As Worksheet
    Dim r As Long
    On Error Resume Next
    Set ws = GetSheet(SH_CONTROL)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    For r = 1 To 30
        If StrComp(CellText(ws.Cells(r, 1)), label, vbTextCompare) = 0 Then
            GetStatus = CellText(ws.Cells(r, 2))
            Exit Function
        End If
    Next r
End Function
