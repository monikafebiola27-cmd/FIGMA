Option Explicit

' Treasury FX Deal Tracker Macro
' This macro reviews every FX deal on the "FX Deals" worksheet and updates
' the Status column based on each deal's maturity date.
Public Sub UpdateFXDealStatuses()
    ' Declare worksheet and row variables.
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowNumber As Long
    
    ' Declare variables used to check the maturity date.
    Dim maturityDate As Date
    Dim daysUntilMaturity As Long
    
    ' Set the worksheet that contains the FX deal tracker.
    Set ws = ThisWorkbook.Worksheets("FX Deals")
    
    ' Find the last used row by looking up from the bottom of column A.
    ' Column A contains the Deal ID, so it should be filled for each deal.
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Loop through each deal, starting on row 2 because row 1 contains headers.
    For rowNumber = 2 To lastRow
        ' Only process the row if the Maturity Date cell contains a valid date.
        If IsDate(ws.Cells(rowNumber, "F").Value) Then
            maturityDate = CDate(ws.Cells(rowNumber, "F").Value)
            daysUntilMaturity = DateDiff("d", Date, maturityDate)
            
            ' If the maturity date is before today, mark the deal as matured.
            If maturityDate < Date Then
                ws.Cells(rowNumber, "H").Value = "Matured"
                ws.Range("A" & rowNumber & ":H" & rowNumber).Interior.Color = RGB(255, 199, 206) ' Light red
            
            ' If the maturity date is today, mark the deal as due today.
            ElseIf maturityDate = Date Then
                ws.Cells(rowNumber, "H").Value = "Due Today"
                ws.Range("A" & rowNumber & ":H" & rowNumber).Interior.Color = RGB(255, 192, 0) ' Orange
            
            ' If the maturity date is within the next 7 days, mark it as due soon.
            ElseIf daysUntilMaturity <= 7 Then
                ws.Cells(rowNumber, "H").Value = "Due Soon"
                ws.Range("A" & rowNumber & ":H" & rowNumber).Interior.Color = RGB(255, 255, 0) ' Yellow
            
            ' Otherwise, mark the deal as normal and clear any color from columns A to H.
            Else
                ws.Cells(rowNumber, "H").Value = "Normal"
                ws.Range("A" & rowNumber & ":H" & rowNumber).Interior.ColorIndex = xlNone
            End If
        Else
            ' If the maturity date is missing or not a valid date, leave the user
            ' a clear status and remove any previous color from columns A to H.
            ws.Cells(rowNumber, "H").Value = "Invalid Maturity Date"
            ws.Range("A" & rowNumber & ":H" & rowNumber).Interior.ColorIndex = xlNone
        End If
    Next rowNumber
End Sub
