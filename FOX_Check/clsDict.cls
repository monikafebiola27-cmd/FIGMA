VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' =====================================================================
' FOX_Check  |  clsDict  (class module)
' Ordered, string-keyed dictionary that runs on Excel for Windows and
' Excel for Mac. No Scripting.Dictionary (Windows only), no late binding.
'   d.Item(key) = value    adds or replaces, never raises
'   d.Item(key)            the value, or Empty when the key is absent
'   d.Exists(key)          True / False
'   d.Keys                 0-based Variant array of the keys in insertion order
'   d.Count                number of keys
' Keys are compared case-insensitively (VBA Collection rules).
' =====================================================================

Private mIndex As Collection        ' "k" & key -> position in mKeys / mVals
Private mKeys() As String
Private mVals() As Variant
Private mCount As Long
Private mCap As Long

Private Sub Class_Initialize()
    Set mIndex = New Collection
    mCap = 16
    ReDim mKeys(1 To mCap)
    ReDim mVals(1 To mCap)
    mCount = 0
End Sub

' Position of a key (1..Count), 0 when the key is absent.
Private Function PosOf(ByVal key As String) As Long
    Dim p As Variant
    p = 0
    On Error Resume Next
    p = mIndex.Item("k" & key)
    If Err.Number <> 0 Then
        Err.Clear
        p = 0
    End If
    On Error GoTo 0
    PosOf = CLng(p)
End Function

Private Function AddKey(ByVal key As String) As Long
    If mCount >= mCap Then
        mCap = mCap * 2
        ReDim Preserve mKeys(1 To mCap)
        ReDim Preserve mVals(1 To mCap)
    End If
    mCount = mCount + 1
    mKeys(mCount) = key
    mIndex.Add mCount, "k" & key
    AddKey = mCount
End Function

Public Property Get Count() As Long
    Count = mCount
End Property

Public Function Exists(ByVal key As String) As Boolean
    Exists = (PosOf(key) > 0)
End Function

Public Property Get Item(ByVal key As String) As Variant
    Dim p As Long
    p = PosOf(key)
    If p = 0 Then
        Item = Empty
    ElseIf IsObject(mVals(p)) Then
        Set Item = mVals(p)
    Else
        Item = mVals(p)
    End If
End Property

Public Property Let Item(ByVal key As String, ByVal value As Variant)
    Dim p As Long
    p = PosOf(key)
    If p = 0 Then p = AddKey(key)
    If IsObject(value) Then
        Set mVals(p) = value
    Else
        mVals(p) = value
    End If
End Property

' Keys in insertion order as a 0-based Variant array (an empty array when the dictionary is empty).
Public Function Keys() As Variant
    Dim a() As Variant
    Dim i As Long
    If mCount = 0 Then
        Keys = Array()
        Exit Function
    End If
    ReDim a(0 To mCount - 1)
    For i = 1 To mCount
        a(i - 1) = mKeys(i)
    Next i
    Keys = a
End Function

Public Sub RemoveAll()
    Set mIndex = New Collection
    mCap = 16
    ReDim mKeys(1 To mCap)
    ReDim mVals(1 To mCap)
    mCount = 0
End Sub
