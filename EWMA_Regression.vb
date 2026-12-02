Public Sub RunAreaForecasts(ByVal wbName As String)
Dim ws As Worksheet, wsSummary As Worksheet, wsPred As Worksheet, areas As Object, lastRow As Long
Dim i As Long, j As Long, area As String, key As Variant, alpha As Double, n As Long
Dim nWb As Workbook
   
   ' EWMA smoothing factor
   alpha = 0.3
   Set tt = Workbooks(wbName)
   tt.Sheets(1).Name = "Synthetic Dataset"
   tt.Sheets.Add after:=tt.Sheets(tt.Worksheets.Count)
   tt.Sheets(2).Name = "Hierarchy"
   Call getUniqueWCs(tt.Sheets(1), tt.Sheets(2), WorksheetFunction.Match("Workcenter", tt.Sheets(1).Rows(1), 0))
      
   Set ws = Workbooks(wbName).Worksheets("Synthetic Dataset")
   Set areas = CreateObject("Scripting.Dictionary")
   Set HierarchySh = Workbooks(wbName).Sheets("Hierarchy")
   Let lastArea = HierarchySh.Cells(Rows.Count, 1).End(xlUp).Row
     
   ' Identify unique areas
   For i = 2 To lastArea
       area = Trim(CStr(HierarchySh.Cells(i, 1).Value))
       If area <> "" Then
           If Not areas.Exists(area) Then
               areas.Add area, True
           End If
       End If
   Next i
   
   Set nWb = Workbooks(Workbooks.Add.Name)
   ' Create or clear output worksheets
   Set wsSummary = nWb.Sheets(1)
   wsSummary.Name = "Model_Summary"
   nWb.Sheets.Add after:=nWb.Sheets(nWb.Sheets.Count)
   Set wsPred = nWb.Sheets(2)
   wsPred.Name = "Predictions"
   
   wsSummary.Cells.Clear
   wsPred.Cells.Clear
   ' Summary headers
   wsSummary.Range("A1:H1").Value = Array( _
       "Area", "Observations", "Slope", "Intercept", _
       "Regression MAE", "Regression RMSE", _
       "EWMA MAE", "EWMA RMSE")
   ' Prediction headers
   wsPred.Range("A1:G1").Value = Array( _
       "Area", "Source Row", "Production", _
       "Actual Hours", "Regression Prediction", _
       "EWMA Prediction", "Regression Residual")
   
   j = 2
   

   ' Process every area
   For Each key In areas.Keys
      procesamientos = procesamientos + 1
      If procesamientos > 1 Then
             nWb.Sheets.Add after:=nWb.Sheets(nWb.Sheets.Count)
             Set wsSummary = nWb.Sheets(nWb.Sheets.Count)
             Call setHeader("Model_Summary", wsSummary)
             nWb.Sheets.Add after:=nWb.Sheets(nWb.Sheets.Count)
             Set wsPred = nWb.Sheets(nWb.Sheets.Count)
             Call setHeader("Predictions", wsPred)
      End If
      Call ProcessArea(CStr(key), ws, wsSummary, wsPred, j, alpha)
      wsSummary.Name = "Model_Summary_" & CStr(key)
      wsPred.Name = "Predictions_" & CStr(key)
   Next key
   
   
    
    Call summarizeModels(Workbooks(wsSummary.Parent.Name))


   MsgBox "Forecasting completed for " & _
          areas.Count & " areas.", vbInformation
          
        
End Sub
Public Sub getUniqueWCs(ByVal inSh As Worksheet, ByVal outSh As Worksheet, ByVal colOfInterest)

inSh.Range(inSh.Cells(1, colOfInterest), inSh.Cells(Rows.Count, colOfInterest)).Copy
outSh.Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
outSh.Range("A1").CurrentRegion.RemoveDuplicates Columns:=1, Header:=xlYes



End Sub
Public Sub summarizeModels(ByVal wb As Workbook)
Dim sh As Worksheet, sumSh As Worksheet

    Set sumSh = Workbooks(Workbooks.Add.Name).Sheets(1)
    sumSh.Range("A1:H1").Value = Array("Area", "Observations", "Slope", "Intercept", "Regression MAE", "Regression RMSE", "EWMA MAE", "EWMA RMSE")

    For Each sh In wb.Sheets
        If InStr(1, UCase(sh.Name), "MODEL_SUMMARY", vbBinaryCompare) >= 1 Then
            lCol = sh.Cells(1, Columns.Count).End(xlToLeft).Column
            outputRow = sumSh.Cells(Rows.Count, 1).End(xlUp).Row + 1
            sh.Range(sh.Cells(2, 1), sh.Cells(2, lCol)).Copy
            sumSh.Range(sumSh.Cells(outputRow, 1), sumSh.Cells(outputRow, lCol)).PasteSpecial xlPasteValuesAndNumberFormats
        End If
    Next sh


    


End Sub
Public Sub setHeader(ByVal sHeaderType As String, ByVal wSh As Worksheet)


    Select Case UCase(sHeaderType)
        Case Is = "MODEL_SUMMARY"
            wSh.Range("A1:H1").Value = Array( _
            "Area", "Observations", "Slope", "Intercept", _
            "Regression MAE", "Regression RMSE", _
            "EWMA MAE", "EWMA RMSE")
            wSh.Name = "Model_Summary"
        Case Is = "PREDICTIONS"
              wSh.Range("A1:G1").Value = Array( _
            "Area", "Source Row", "Production", _
            "Actual Hours", "Regression Prediction", _
            "EWMA Prediction", "Regression Residual")
            wSh.Name = "Predictions"
    End Select
    

End Sub
Private Sub ProcessArea(ByVal areaName As String, ws As Worksheet, wsSummary As Worksheet, wsPred As Worksheet, ByRef outputRow As Long, ByVal alpha As Double)
Dim lastRow As Long, i As Long, n As Long, x As Double, y As Double, sumX As Double, sumY As Double, sumXY As Double, sumX2 As Double, slope As Double, intercept As Double, predicted As Double, residual As Double
Dim maeReg As Double, rmseReg As Double, maeEWMA As Double, rmseEWMA As Double, sumAbsReg As Double, sumSqReg As Double, sumAbsEWMA As Double, sumSqEWMA As Double, ewmaRate As Double, actualRate As Double, ewmaPrediction As Double, firstObservation As Boolean
Dim newTemp As Worksheet


   Call turnAppSettingsOff
   
   Debug.Print (wsSummary.Parent.Name)
   ws.AutoFilterMode = False
   quantityProducedX = WorksheetFunction.Match("Quantity Produced", ws.Rows(1), 0)
   workedHoursY = WorksheetFunction.Match("Actual Worked Hours", ws.Rows(1), 0)
   areaNameCol = WorksheetFunction.Match("Workcenter", ws.Rows(1), 0)
   
   ws.Range("A1").Sort kEY1:=ws.Columns(areaNameCol), Order1:=xlDescending
   ws.Range("A1").CurrentRegion.AutoFilter Field:=areaNameCol, Criteria1:=areaName
   ws.Range("A1").CurrentRegion.Copy
   
   Set newTemp = Workbooks(Workbooks.Add.Name).Sheets(1)
   ws.Range("A1").CurrentRegion.Copy
   newTemp.Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
   
   Let lastRow = newTemp.Cells(Rows.Count, areaNameCol).End(xlUp).Row
   ws.AutoFilterMode = False
   
   
   
   ' FIRST PASS: Calculate regression values
   For i = 2 To lastRow
       If Len(newTemp.Cells(i, areaNameCol).Value) = 0 Then
        Exit For
       End If
       If Trim(CStr(newTemp.Cells(i, areaNameCol).Value)) = areaName Then
           If IsNumeric(newTemp.Cells(i, quantityProducedX).Value) And IsNumeric(newTemp.Cells(i, workedHoursY).Value) Then
               x = CDbl(newTemp.Cells(i, quantityProducedX).Value)
               y = CDbl(newTemp.Cells(i, workedHoursY).Value)
               n = n + 1
               sumX = sumX + x
               sumY = sumY + y
               sumXY = sumXY + x * y
               sumX2 = sumX2 + x * x
           End If
       End If
   Next i
   
   If n < 2 Then Exit Sub
   ' Calculate linear regression and  y = intercept + slope * x
   If Abs(n * sumX2 - sumX * sumX) < 0.000000001 Then
       Exit Sub
   End If
   
   '
   slope = (n * sumXY - sumX * sumY) / (n * sumX2 - sumX * sumX)
   intercept = (sumY - slope * sumX) / n

   ' SECOND PASS: Generate predictions
   outputRow = 2
   firstObservation = True
   For i = 2 To lastRow
        If Len(newTemp.Cells(i, areaNameCol).Value) = 0 Then
            Exit For
        End If
       If Trim(CStr(newTemp.Cells(i, areaNameCol).Value)) = areaName Then
           If IsNumeric(newTemp.Cells(i, quantityProducedX).Value) And IsNumeric(newTemp.Cells(i, workedHoursY).Value) Then
               x = CDbl(newTemp.Cells(i, quantityProducedX).Value)
               y = CDbl(newTemp.Cells(i, workedHoursY).Value)
               ' LINEAR REGRESSION
               predicted = intercept + slope * x
               residual = y - predicted
               sumAbsReg = sumAbsReg + Abs(residual)
               sumSqReg = sumSqReg + residual ^ 2
               ' EWMA PRODUCTION-BASED FORECAST
               If firstObservation Then
                   ' Initialize productivity using first observation
                   If x <> 0 Then
                       ewmaRate = y / x
                   Else
                       ewmaRate = 0
                   End If
                   ewmaPrediction = 0
                   firstObservation = False
               Else
                   ' Predict using previous smoothed productivity
                   ewmaPrediction = x * ewmaRate
                   sumAbsEWMA = sumAbsEWMA + Abs(y - ewmaPrediction)
                   sumSqEWMA = sumSqEWMA + (y - ewmaPrediction) ^ 2
                   ' Update EWMA after prediction
                   If x <> 0 Then
                       actualRate = y / x
                       ewmaRate = alpha * actualRate + (1 - alpha) * ewmaRate
                   End If
               End If
               ' Export predictions
               wsPred.Cells(outputRow, 1).Value = areaName
               wsPred.Cells(outputRow, 2).Value = i
               wsPred.Cells(outputRow, 3).Value = x
               wsPred.Cells(outputRow, 4).Value = y
               wsPred.Cells(outputRow, 5).Value = predicted
               wsPred.Cells(outputRow, 6).Value = ewmaPrediction
               wsPred.Cells(outputRow, 7).Value = residual
               outputRow = outputRow + 1
           End If
       End If
   Next i
   '-----------------------------------------
   ' CALCULATE MODEL ERRORS
   '-----------------------------------------
   maeReg = sumAbsReg / n
   rmseReg = Sqr(sumSqReg / n)
   ' EWMA has no prediction for its first observation
   If n > 1 Then
       maeEWMA = sumAbsEWMA / (n - 1)
       rmseEWMA = Sqr(sumSqEWMA / (n - 1))
   End If
   '-----------------------------------------
   ' EXPORT SUMMARY
   '-----------------------------------------

   SummaryRow = wsSummary.Cells(wsSummary.Rows.Count, "A").End(xlUp).Row + 1
   wsSummary.Cells(SummaryRow, 1).Value = areaName
   wsSummary.Cells(SummaryRow, 2).Value = n
   wsSummary.Cells(SummaryRow, 3).Value = slope
   wsSummary.Cells(SummaryRow, 4).Value = intercept
   wsSummary.Cells(SummaryRow, 5).Value = maeReg
   wsSummary.Cells(SummaryRow, 6).Value = rmseReg
   wsSummary.Cells(SummaryRow, 7).Value = maeEWMA
   wsSummary.Cells(SummaryRow, 8).Value = rmseEWMA
   

    Workbooks(newTemp.Parent.Name).Close False
  

   Call turnAppSettingsOn
   
   
End Sub
Public Function getEstimationTab(ByVal sheetName As String, Optional wbName As String) As Worksheet
   On Error Resume Next
   
   If wbName <> "" Then
    Set wb = Workbooks(wbName)
   Else
    Set wb = Workbooks(Workbooks.Add.Name)
   End If
   
   Select Case UCase(sSheetName)
        Case Is = "MODEL_SUMMARY"
            
        Case Is = "PREDICTIONS"
       
        Case Is = ""
        
    End Select
   Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
   On Error GoTo 0
   If GetOrCreateSheet Is Nothing Then
       Set GetOrCreateSheet = _
           ThisWorkbook.Worksheets.Add( _
           after:=ThisWorkbook.Worksheets( _
           ThisWorkbook.Worksheets.Count))
       GetOrCreateSheet.Name = sheetName
   End If
End Function
Public Function EWMAUpdate(ByVal previousValue As Double, ByVal actualValue As Double, ByVal alpha As Double) As Double
   EWMAUpdate = alpha * actualValue + (1 - alpha) * previousValue
End Function
Public Sub SelectFileForTesting()
Dim wb As Workbook

fmTesting.lbFileEntry.Clear
For Each wb In Application.Workbooks
    Debug.Print (wb.Name)
    fmTesting.lbFileEntry.AddItem wb.Name
Next
    fmTesting.Show
    


End Sub


