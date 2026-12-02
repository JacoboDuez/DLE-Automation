Public Sub RenameFiles(ByVal sPath As String)
Dim wb As Workbook, sh As Worksheet, sFileName As String

    sFileName = Dir(sPath)
    iFileCount = 0
    On Error Resume Next
    
    Do While sFileName <> ""
        If InStr(1, UCase(sFileName), ".XLS", vbBinaryCompare) >= 1 Or InStr(1, UCase(sFileName), ".CSV", vbBinaryCompare) >= 1 Then
            Workbooks.Open sPath & sFileName
            Set wb = Workbooks(sFileName)
            iFileCount = iFileCount + 1
            If wb.Worksheets.Count = 1 Then
                Set sh = wb.Sheets(1)
                timePeriodPos = 0
                timePeriodPos = WorksheetFunction.Match("Time Period:*", sh.Columns(1), 0)
                sDateRange = Replace(sh.Cells(timePeriodPos, 2).Value, "Selected Range of Dates", "")
                sFromDTRange = Split(sDateRange, "-")(0)
                sToDTRange = Split(sDateRange, "-")(1)
                sFromHumanReadable = Replace(getDayPerDate(sFromDTRange), ",", " ")
                sToHumanReadable = Replace(getDayPerDate(sToDTRange), ",", " ")
                Call setlabel(wb.Name)
                Application.DisplayAlerts = False
                priorFileName = wb.Name
                If InStr(1, UCase(sFileName), ".CSV", vbBinaryCompare) >= 1 Then
                    terminaison = ".csv"
                Else
                    terminaison = ".xls"
                End If
                wb.SaveAs sPath & "Paid_Hours_From_" & sFromHumanReadable & "_To_" & sToHumanReadable & "_" & Replace(Replace(sDateRange, "/", " "), "-", "") & terminaison
                wb.Close False
                Kill sPath & priorFileName
            Else
                iByPassCount = 1
                wb.SaveAs "ByPassed_" & iByPassCount & ".xlsx"
                wb.Close False
            End If
            
        End If
        sFileName = Dir
    Loop
    
End Sub
Public Function generatePivot(ByVal inSh As Worksheet) As Worksheet
Dim mainWb As Workbook, outSh As Worksheet, pastingSh As Worksheet
Dim pc As PivotCache, pt As PivotTable, Rng As Range, mainRow As Long, lastRow As Long, lastCol As Long
Dim userResponse As VbMsgBoxResult

    On Error GoTo ErrorHandler

    ' Identify source workbook
    Set mainWb = inSh.Parent

    ' Find the header row
    mainRow = Application.Match("Person Name", inSh.Columns(1), 0)

    ' Determine the source data boundaries
    lastRow = inSh.Cells(inSh.Rows.Count, 1).End(xlUp).Row
    lastCol = inSh.Cells(mainRow, inSh.Columns.Count).End(xlToLeft).Column

    ' Establish source data range
    Set Rng = inSh.Range( _
        inSh.Cells(mainRow, 1), _
        inSh.Cells(lastRow, lastCol))

    ' Create output worksheet
    Set outSh = mainWb.Worksheets.Add( _
        after:=mainWb.Worksheets(mainWb.Worksheets.Count))

    outSh.Name = "Pivot Original"

    ' Create PivotCache
    Set pc = mainWb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=Rng.Address(ReferenceStyle:=xlR1C1, External:=True), _
        Version:=xlPivotTableVersion15)

    ' Create PivotTable
    Set pt = pc.CreatePivotTable( _
        TableDestination:=outSh.Cells(3, 1), _
        TableName:="HoursPerCostCenter")

    ' Configure PivotTable
    With pt
        .ColumnGrand = True
        .HasAutoFormat = True
        .DisplayErrorString = False
        .DisplayNullString = True
        .EnableDrilldown = True
        .ErrorString = ""
        .MergeLabels = False
        .NullString = ""
        .PageFieldOrder = 2
        .PageFieldWrapCount = 0
        .PreserveFormatting = True
        .RowGrand = True
        .SaveData = True
        .PrintTitles = False
        .RepeatItemsOnEachPrintedPage = True
        .TotalsAnnotation = False
        .CompactRowIndent = 1
        .InGridDropZones = False
        .DisplayFieldCaptions = True
        .DisplayMemberPropertyTooltips = False
        .DisplayContextTooltips = True
        .ShowDrillIndicators = True
        .PrintDrillIndicators = False
        .AllowMultipleFilters = False
        .SortUsingCustomLists = True
        .FieldListSortAscending = False
        .ShowValuesRow = False
        .CalculatedMembersInFilters = False
        .RowAxisLayout xlCompactRow
    End With

    ' Configure PivotCache
    With pt.PivotCache
        .RefreshOnFileOpen = False
        .MissingItemsLimit = xlMissingItemsDefault
    End With

    ' Repeat labels
    pt.RepeatAllLabels xlRepeatLabels

    ' Configure Row Field
    With pt.PivotFields("Cost Center")
        .Orientation = xlRowField
        .Position = 1
    End With

    ' Add Values Field
    pt.AddDataField _
        pt.PivotFields("All Worked Total"), _
        "Sum of All Worked Total", _
        xlSum

    ' Create worksheet for pasted values
    Set pastingSh = mainWb.Worksheets.Add( _
        after:=mainWb.Worksheets(mainWb.Worksheets.Count))

    pastingSh.Name = "Pivot Pasted"

    ' Copy PivotTable results and paste as values
    outSh.Range("A3").CurrentRegion.Copy

    pastingSh.Cells(1, 1).PasteSpecial xlPasteValues

    Application.CutCopyMode = False

    ' Validate pasted data
    If pastingSh.Cells(pastingSh.Rows.Count, 1).End(xlUp).Row > 2 Then
        Set generatePivot = pastingSh
    Else

        userResponse = MsgBox( _
            "Error posting the file output as a Pivot Sheet", _
            vbCritical, _
            "Error in Function generatePivot")

        Set generatePivot = Nothing

    End If

    Exit Function

ErrorHandler:

    Application.CutCopyMode = False

    MsgBox _
        "Error in generatePivot:" & vbCrLf & _
        "Error Number: " & Err.Number & vbCrLf & _
        "Description: " & Err.Description, _
        vbCritical, _
        "Pivot Table Creation Error"

    Set generatePivot = Nothing

End Function
Public Sub setlabel(ByVal sFileName As String)
    Dim docSenseLabel As SensitivityLabel, LabelInfo As Office.LabelInfo, wb As Workbook

    Set wb = Workbooks(sFileName)
    Set docSenseLabel = wb.SensitivityLabel
    Set LabelInfo = docSenseLabel.CreateLabelInfo()
    
    With LabelInfo
        .AssignmentMethod = MsoAssignmentMethod.AUTO
        .LabelId = "eafdac3b-4115-4c64-bf62-f9099ec36d84"
        .LabelName = "InternalAndPartners"
        .SiteId = "5047bca2-da88-442e-a09a-d9b8af692adc"
    End With

    docSenseLabel.setlabel LabelInfo, LabelInfo
    
End Sub
Public Function getSheetIndexByName(ByVal sPath As String, ByVal shName As String) As Byte
Dim wb As Workbook, foundSh As Worksheet, actualFileName As String

    sFile = Dir(sPath)
    
    Do While sFile <> ""
        iFileCount = iFileCount + 1
        actualFileName = sFile
        sFile = Dir
    Loop

    If iFileCount = 1 Then
        Workbooks.Open sPath & actualFileName
        Set wb = Workbooks(actualFileName)
        iIndex = 0
        For Each wSh In wb.Worksheets
            iIndex = iIndex + 1
            If InStr(1, UCase(wSh.Name), UCase(shName), vbBinaryCompare) >= 1 Then
                actualShIndex = iIndex
                Exit For
            End If
        Next
    End If
    
    If actualShIndex = 0 Then
        MsgBox "The sheet or file could not be found", vbCritical, "Fatal Automation Error"
        Exit Function
    End If
    
    
    getSheetIndexByName = actualShIndex
    
End Function
Public Sub RefreshDLEQuery(ByVal sStartDate As String, ByVal sEndDate As String, ByVal DLEType As String)
Dim wb As Workbook, qSh As Worksheet, DLESh As Worksheet

    sPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\DLE File Query\"
    sFile = Dir(sPath)
    
    Do While sFile <> ""
        iFileCount = iFileCount + 1
        actualFileName = sFile
        sFile = Dir
    Loop

    If iFileCount = 1 Then
        Workbooks.Open sPath & actualFileName
        Set wb = Workbooks(actualFileName)
        Set DLESh = wb.Sheets(getSheetIndexByName(sPath, "DLE REPORT"))
        Set qSh = wb.Sheets(getSheetIndexByName(sPath, "SALINEDATA"))
    End If

    'Aplico un  try catch, (JS Notation), try: except ex: (Python Notation)
    On Error Resume Next
    ' I identify the columns containing the startDate and endDate
    stDateCol = 0
    frDateCol = 0
    reportTypeCol = 0
    stDateCol = WorksheetFunction.Match("*Start date*", DLESh.Rows(4), 0)
    frDateCol = WorksheetFunction.Match("End date*", DLESh.Rows(4), 0)
    reportTypeCol = WorksheetFunction.Match("*Report*", DLESh.Rows(4), 0)
        
    If stDateCol <> 0 And frDateCol <> 0 Then
        DLESh.Cells(5, stDateCol).Value = sStartDate
        DLESh.Cells(5, frDateCol).Value = sEndDate
        DLESh.Cells(5, reportTypeCol).Value = DLEType
    Else
        MsgBox "The program failed to identify the input sheets", vbCritical, "Program Standardization Failure"
        GoTo ErrorHandler
    End If
    
    
    ' I simply refresh the SQL Query after modifying the params used for the DLE Calculation (DateFrom, DateTo)
    For Each lo In qSh.ListObjects
        If Not lo.QueryTable Is Nothing Then
              If InStr(1, lo.QueryTable.Connection, connName, vbTextCompare) > 0 Then
                            TableName = lo.Name
                            ' Refresh the SQL query
                            lo.QueryTable.Refresh BackgroundQuery:=False
              End If
        End If
    Next

ErrorHandler:


End Sub
Public Sub SummarizePaidHours(ByVal sPaidPath As String, ByVal sEmpsPerCostCenter As String)
Dim ccSumSh As Worksheet, paidSh As Worksheet

    
    sFile = Dir(sPath)
    
    Do While sFile <> ""
        iFileCount = iFileCount + 1
        actualFileName = sFile
        sFile = Dir
    Loop

    If iFileCount = 1 Then
        Workbooks.Open sPath & actualFileName
        Set wb = Workbooks(actualFileName)
        Set sPaid = getSheet(sPaidPath, "DLE REPORT")
        Set qSh = getSheet(sPath, "SALINEDATA")
    End If


End Sub
Public Function getDayPerDate(ByVal myDate As String) As String
Dim d As Date

    d = DateValue(myDate)
    getDayPerDate = Format(d, "dddd,mmmm d")

End Function
Public Sub createPath(ByVal sThePath As String)
Dim objFileSys As Object, sConcatPath As String

    Set objFileSys = CreateObject("Scripting.FileSystemObject")
    
    pathByChunks = Split(sThePath, "\")
    sConcatPath = ""
    
    For t = 0 To UBound(pathByChunks)
        If sConcatPath = "" Then
            iAmountOfChunks = iAmountOfChunks + 1
            sConcatPath = pathByChunks(t)
        Else
            sConcatPath = sConcatPath & "\" & pathByChunks(t)
            iAmountOfChunks = iAmountOfChunks + 1
        End If
        If Not objFileSys.FolderExists(sConcatPath) Then
            If iAmountOfChunks > 2 Then
                MkDir sConcatPath
            End If
        End If
    Next t
        
   'MkDir sThePath

End Sub
Public Sub VerifyPathExistence(ByVal sPathUrl As String)
Dim fsObj As Object

    Set fsObj = CreateObject("Scripting.FileSystemObject")
    
    If Not fsObj.FolderExists(sPathUrl) Then
        Call createPath(sPathUrl)
    End If
    

End Sub
Public Sub main()
Dim sPath As String, stringToArray As String, selectedFiles As Variant, tempWb As Worksheet

Call turnAppSettingsOff
    
    Let sPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\"
    Let sPaidPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\Paid Hours\"
    Let sCostCenterPerPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\Emp per Cost Center\"
    
    
'    'I check that the paths are existent and creates it in case it hasn't yet been saved
    Call VerifyPathExistence(sPath)
    Call VerifyPathExistence(sPaidPath)
    Call VerifyPathExistence(sCostCenterPerPath)
    
    RenameFiles (sPaidPath)
    
    stringToArray = populateUserform(sPaidPath)
    If Len(stringToArray) = 0 Then
        GoTo ErrorHandler
    End If
    selectedFiles = Split(stringToArray, "- -")
    
    sFileName = Dir(sCostCenterPerPath)
    Do While sFileName <> ""
        iFileCount = iFileCount + 1
        employeePerWC = sFileName
        sFileName = Dir
    Loop
    
    If iFileCount = 0 Then
        GoTo ErrorHandler
    Else
        If iFileCount = 1 Then
            Workbooks.Open sCostCenterPerPath & employeePerWC
            Set empPerWC = Workbooks(employeePerWC).Sheets(1)
        Else
            GoTo ErrorHandler
        End If
    End If
    
    If fmFileSelection.lbFileSelection.Value = "All" Then
        Erase selectedFiles
        iFileCounter = 0
        For x = 1 To fmFileSelection.lbFileSelection.ListCount - 1
            If UCase(fmFileSelection.lbFileSelection.List(x)) <> "ALL" Then
                iFileCounter = iFileCounter + 1
                selectedFiles(iFileCounter) = fmFileSelection.lbFileSelection.List(x)
            End If
        Next x
    Else
        For i = 1 To UBound(selectedFiles)
           Debug.Print (selectedFiles(i))
           sFileSelected = selectedFiles(i)
           fileParams = Replace(selectedFiles(i), "Paid_Hours_From_", "")
'           sFrom = Split(fileParams, "_To_")(0)
'           sTo = Split(Split(fileParams, "_To_")(1), "_")(0)
           Debug.Print (sPaidPath)
           Workbooks.Open sPaidPath & "\" & sFileSelected
           Set tempWb = Workbooks(sFileSelected).Sheets(1)
           selectedRangeRow = 0
           selectedRangeRow = WorksheetFunction.Match("*Selected Range of Dates*", tempWb.Columns(2), 0)
           If selectedRangeRow <> 0 Then
               sFrom = WorksheetFunction.Clean(Trim(Split(Replace(tempWb.Cells(selectedRangeRow, 2).Value, "Selected Range of Dates", ""), "-")(0)))
               sTO = WorksheetFunction.Clean(Trim(Split(Replace(tempWb.Cells(selectedRangeRow, 2).Value, "Selected Range of Dates", ""), "-")(1)))
           Else
            MsgBox "Fatal Failure on the Date Range data acquisition", vbCritical, "Fatal Error!"
            GoTo ErrorHandler
           End If
           Call RefreshDLEQuery(sFrom, sTO, fmFileSelection.lbDLEType.Value)
           Call LookUpCostCenter(employeePerWC, tempWb)
           Set pivotSh = generatePivot(tempWb)
           For Each wb In Application.Workbooks
            If InStr(1, UCase(wb.Name), "DLE_SALINE", vbBinaryCompare) >= 1 Then
                dleAssigned = True
                Set DLESh = wb.Sheets(1)
                Exit For
            End If
           Next wb
           Call assignHours(pivotSh, DLESh)
           Workbooks(tempWb.Parent.Name).Close False
           'Call SendEmail
           Call turnAppSettingsOn
        Next i
    End If


ErrorHandler:

    Call turnAppSettingsOn

End Sub
Public Sub assignHours(ByVal hoursSh As Worksheet, ByVal dleSheet As Worksheet)
Dim bAssigned As Variant, alertWb As Workbook, alertsDict As Object

  On Error Resume Next
  SumOfAllWorkedCol = 0
  CostCentersCol = 0
  SumOfAllWorkedCol = WorksheetFunction.Match("Sum of ALl Worked Total", hoursSh.Rows(1), 0)
  CostCentersCol = WorksheetFunction.Match("Row Labels", hoursSh.Rows(1), 0)
  DLECC_LookUp = 3
  actualHeader = 0
  ReportCol = 0
  StartDateCol = 0
  EndDateCol = 0
  
  Set alertsDict = CreateObject("Scripting.Dictionary")
  
  
  For x = 1 To dleSheet.Cells(Rows.Count, DLECC_LookUp).End(xlUp).Row
        paidMODHours = 0
        paidMODHours = WorksheetFunction.Match("Paid hours MOD", dleSheet.Rows(x), 0)
        If paidMODHours > 0 Then
            actualHeader = x
            StartDateCol = WorksheetFunction.Match("*Start Date*", dleSheet.Rows(actualHeader - 1), 0)
            EndDateCol = WorksheetFunction.Match("*End Date*", dleSheet.Rows(actualHeader - 1), 0)
            Exit For
        End If
  Next x
  
  If CostCentersCol > 0 And SumOfAllWorkedCol > 0 Then
    hoursSh.Cells(1, CostCentersCol).Value = "Cost Center"
  Else
    GoTo ErrorHandler
  End If
  
  bTriggerAlert = False
  
  ' I start migrating all the data
  For x = actualHeader To dleSheet.Cells(Rows.Count, DLECC_LookUp).End(xlUp).Row
    bProceed = False
    If Left(WorksheetFunction.Clean(Trim(dleSheet.Cells(x, DLECC_LookUp).Value)), 2) = "S" Then
        bProceed = True
    End If
    If Len(WorksheetFunction.Clean(Trim(dleSheet.Cells(x, DLECC_LookUp).Value))) >= 8 And Left(WorksheetFunction.Clean(Trim(dleSheet.Cells(x, DLECC_LookUp).Value)), 1) = "S" Then
        bProceed = True
    End If
    If bProceed Then
        actualWC = WorksheetFunction.Clean(Trim(dleSheet.Cells(x, DLECC_LookUp).Value))
        matchPos = 0
        matchPos = WorksheetFunction.Match(actualWC, hoursSh.Columns(CostCentersCol), 0)
        If matchPos > 0 Then
            dleSheet.Cells(x, actualHeader).Value = hoursSh.Cells(matchPos, SumOfAllWorkedCol).Value
            alertsDict.Add actualWC, "Hours Reported"
        Else
            dleSheet.Cells(x, actualHeader).Value = 2
            alertsDict.Add actualWC, "No reported Hours"
            bTriggerAlert = True
        End If
    End If
  Next x
  
  If bTriggerAlert Then
    Set alertWSh = Workbooks(Workbooks.Add.Name).Sheets(1)
    alertsWSh.Cells(1, 1).Value = "Workcenter"
    alertsWSh.Cells(1, 2).Value = "Status"
    iPos = 1
    For Each key In alertsDict.Keys
        iPos = iPos + 1
        alertWSh.Cells(iPos, 1).Value = key
        alertWSh.Cells(iPos, 2).Value = alertsDict(key)
    Next
    Call triggerPowerAutomate(sSharepointPath, alertsWSh)
  End If
ErrorHandler:


End Sub
Public Sub triggerPowerAutomate(ByVal sFullPath As String, Optional wb As Workbook)



End Sub
Public Sub navigateOutAccount()

    currentOutAccount = getOutlookAccount()

End Sub
Public Function getOutlookAccount() As String
Dim outApp As outlook.Application, outAccount As outlook.Account, accountsArr As Variant
Dim sUserMail As String, iAccounts As Byte

    Call turnAppSettingsOff

    Set outApp = CreateObject("Outlook.Application")
    
    Do While Err.Number <> 0
        Set outApp = New outlook.Application
        If Err.Number <> 0 Then
            iCreationAttempts = iCreationAttempts + 1
            If iCreationAttempts = 4 Then
                MsgBox " The Outlook Account function failed", vbCritical, "Fatal Error"
                GoTo ErrorHandler
            End If
        End If
    Loop
    
    
    Let iAccounts = 0
    
    For Each outAccount In outApp.Session.Accounts
'        Debug.Print (outAccount.AccountType)
'        Debug.Print (outAccount.CurrentUser.Address)
'        Debug.Print (outAccount.UserName)
'        Debug.Print (outAccount.ExchangeMailboxServerName)
'        Debug.Print (outAccount.SmtpAddress)
'        Debug.Print (outAccount.Session)
        iAccounts = iAccounts + 1
        accountsArr(iAccounts) = outAccount.SmtpAddress
    Next
    
    If iAccounts = 1 Then
        getOutlookAccount = accountsArr(iAccounts)
    Else
        getOutlookAccount = accountsArr(1)
    End If

ErrorHandler:
    Call turnAppSettingsOn

End Function
Public Function SendEmail(ByVal UserMail As String, ByVal outAccount As String) As String
Dim outMail As Object, outApp As Object
Dim mailStatus  As String, objRegularExpression As RegExp

        mailStatus = ""
        
        Set outApp = New outlook.Application
        Do While Err.Number <> 0
            Set outApp = New outlook.Application
            tries = tries + 1
            Err.Number = 0
            If tries = 10 Then
            MsgBox "No Outlook Object Could be created", vbCritical, "Fatal Outlook Automation Error!!"
            GoTo FinalSection
            End If
        Loop
        
        
        assignedCorrectAccount = False
        
        For Each outAcc In outApp.Session.Accounts
         If outAcc = outAccount Then
          Set outMail = outApp.CreateItem(olMailItem)
            If Err.Number <> 0 Then
                MsgBox "No Outlook e-mail Could be created", vbCritical, "Fatal Outlook Automation Error!!"
                mailStatus = False
                GoTo FinalSection
            End If
          assignedCorrectAccount = True
         End If
        Next outAcc
        
        If Not assignedCorrectAccount Then
             GoTo FinalSection
        End If
        
        Set objRegularExpression = CreateObject("VBScript.RegExp")
        
        If Err.Number <> 0 Then
            MsgBox "No Regular Expression Could be created", vbCritical, "Fatal Outlook Automation Error!!"
            mailStatus = False
            GoTo FinalSection
        End If
        
        objRegularExpression.IgnoreCase = True
        objRegularExpression.Global = True
        objRegularExpression.Pattern = "^([a-zA-Z0-9_\-\.]+)@[a-z0-9-]+(\.[a-z0-9-]+)*(\.[a-z]{2,3})$"
        
        byPass = False
        ' in this Section I verify the existence of the Employee and his/her manager E-Mail
        If Not objRegularExpression.Test(UserMail) Then
            MsgBox "The User E-Mail is not valid !", vbCritical, "Fatal Outlook Automation Error!!"
            mailStatus = "Error with Employee E-Mail does not"
            byPass = True
        End If
        
        Let UserMail = "KLOMEGA Augustina <augustina.klomega@forvia.com>; BERSUDER Christopher <christopher.bersuder@forvia.com>; BESTE Jacob <jacob.beste@forvia.com>; TALEB Hassan <hassan.taleb@forvia.com>; KALINOWSKI Kevin <kevin.kalinowski@forvia.com>; TIGER Gavin <gavin.tiger@forvia.com>; KERIMOVSKI Coskun <coskun.kerimovski@forvia.com>; ELY Scott <scott.ely@forvia.com>; AL-ZUAD Ayaat <ayaat.al-zuad@forvia.com>; EDWARDS Clifton <clifton.edwards@forvia.com>; PORRITT Amy <amy.porritt@forvia.com>; TIMKO John <john.timko@forvia.com>; BUCHANAN Hugh <hugh.buchanan@forvia.com>; HUTSON Jacob <jacob.hutson@forvia.com>; WILLIAMS Christopher <christopher.williams@forvia.com>"

        
        mailStatus = ""
        outMail.Display
        outMail.To = UserMail
        
        outMail.SentOnBehalfOfName = outAccount
        outMail.Body = mailMessage
        outMail.Subject = "DLE Report For " & getCurrentDate("European")  ' X amount of days past due - Urgent Action Needed
        outMail.Forward
        'outMail.Send
        
                
FinalSection:
        
        Set objRegularExpression = Nothing
        Set outMail = Nothing
        Set outApp = Nothing
        
        If Len(mailStatus) = 0 Then
            mailStatus = "Processed Correctly"
        End If

SendEmail = mailStatus

End Function
Public Sub LookUpCostCenter(ByVal empPerCC As String, ByVal paidHours As Worksheet)
Dim eSh As Worksheet
    

    Set eSh = Workbooks(empPerCC).Sheets(1)
    On Error Resume Next
    ' I get all the columns I needft
    personIDCol = WorksheetFunction.Match("Person ID", eSh.Rows(2), 0)
    costCenterReturnCol = WorksheetFunction.Match("LL6", eSh.Rows(2), 0)
    
    ' I obtain the columns
    mainHeader = 0
    mainHeader = WorksheetFunction.Match("Person Name", paidHours.Columns(1), 0)
    If mainHeader > 0 Then
        uapCol = WorksheetFunction.Match("UAP", paidHours.Rows(mainHeader), 0)
        paidHours.Range(paidHours.Cells(1, uapCol), paidHours.Cells(1, uapCol)).Columns.Insert Shift:=xlToRight
        paidHours.Cells(mainHeader, uapCol).Value = "Cost Center"
        uapCol = WorksheetFunction.Match("UAP", paidHours.Rows(mainHeader), 0)
        personID2Col = WorksheetFunction.Match("Person ID", paidHours.Rows(mainHeader), 0)
        costCenterCol = WorksheetFunction.Match("Cost Center", paidHours.Rows(mainHeader), 0)
        allWorkedHours = WorksheetFunction.Match("All Worked Total", paidHours.Rows(mainHeader), 0)
        lastEmployee = paidHours.Cells(Rows.Count, personIDCol).End(xlUp).Row
        For x = mainHeader + 1 To lastEmployee
            matchingWC = 0
            matchingWC = WorksheetFunction.Match(paidHours.Cells(x, personID2Col).Value, eSh.Columns(personIDCol), 0)
            
            If matchingWC > 0 Then
                paidHours.Cells(x, costCenterCol).Value = eSh.Cells(matchingWC, costCenterReturnCol).Value
            Else
                paidHours.Cells(x, costCenterCol).Value = "# N/A"
            End If
        Next x
    Else
        GoTo ErrorHandler
    End If


ErrorHandler:


End Sub
Public Function getUserNetwork() As String
Dim wScript As Object

    Set wScript = CreateObject("wScript.Network")
    getUserNetwork = LCase(wScript.UserName)
    
End Function
Public Function populateUserform(ByVal sPath As String) As Variant
Dim sPaidHoursString As String
    
    dleTypes = "Mid-Day_MonthToDate_Daily_Weekly_Monthly_Quarterly_Semi-Annual_Annual"

    With fmFileSelection
        .lbFileSelection.Clear
        .lbDLEType.Clear
        xFile = Dir(sPath)
        Do While xFile <> ""
            .lbFileSelection.AddItem xFile
            xFile = Dir
        Loop
        For t = 1 To UBound(Split(dleTypes, "_"))
            .lbDLEType.AddItem Split(dleTypes, "_")(t - 1)
        Next t
        .lbFileSelection.Width = 224
        .lbFileSelection.Height = 280
        .Width = 760
        .Height = 470
        .Show
    End With

    If fmFileSelection.lbFileSelection.Value = "All" Then
        bGetAll = True
    End If
    
    iFiles = 0
    For i = 0 To fmFileSelection.lbFileSelection.ListCount - 1
        If bGetAll Then
            iFiles = iFiles + 1
            If iFiles = 1 Then
                sPaidHoursString = fmFileSelection.lbFileSelection.List(i)
            Else
                sPaidHoursString = sPaidHoursString & "- -" & fmFileSelection.lbFileSelection.List(i)
            End If
        Else
            If fmFileSelection.lbFileSelection.Selected(i) And Not bGetAll Then
                iFiles = iFiles + 1
                sPaidHoursString = sPaidHoursString & "- -" & fmFileSelection.lbFileSelection.List(i)
            End If
        End If
    Next i
    
    populateUserform = sPaidHoursString
    
    
End Function
Public Sub testitBruder()
Dim wb As Workbook, wbName As String

    For Each wb In Application.Workbooks
        Debug.Print (wb.Name)
    Next wb



    Set wb = Workbooks("DLE_Saline.xlsx")
    Set sh = wb.Sheets(1)
    
    Debug.Print (sh.Name)
    
    Call copyOutputAsPicture(sh)

End Sub
Public Sub copyOutputAsPicture(ByVal outSh As Worksheet)
Dim outRng As Range, objChart As Object, sImagePath As String

    lR = outSh.Cells(Rows.Count, 3).Row
    lc = outSh.Cells(1, Columns.Count).End(xlToLeft).Column
    
    For t = 1 To lR
        currRowLC = outSh.Cells(t, Columns.Count).End(xlToLeft).Column
        If currRowLC > lc Then
            iterationsWithoutImprovement = 0
            lc = currRowLC
            Exit For
        Else
            iterationsWithoutImprovement = iterationsWithoutImprovement + 1
        End If
        If iterationsWithoutImprovement = 20 Then
            Exit For
        End If
    Next t
    
    Set outRng = outSh.Range(outSh.Cells(1, 1), outSh.Cells(lR, lc))
    
    outRng.CopyPicture xlScreen, xlPicture
    
    Set objChart = oWs.ChartObjects.Add(Left:=0, Top:=0, Width:=lWidth, Height:=lHeight)

    sImageName = "DLE_Image_" & getCurrentDate("AMERICAN", "_") & ".jpg"

     objChart.Activate
     With objChart.Chart
      .Paste
      .Export Filename:=sImagePath & "\" & sImageName, Filtername:="JPG"
     End With
    
     objChart.Delete
    


End Sub
Public Sub turnAppSettingsOn()

With Application
    .Calculation = xlCalculationAutomatic
    .DisplayAlerts = True
    .DisplayStatusBar = True
    .EnableEvents = True
    .ScreenUpdating = True
End With

End Sub
Public Sub turnAppSettingsOff()

With Application
    .Calculation = xlCalculationManual
    .DisplayAlerts = False
    .DisplayStatusBar = False
    .EnableEvents = False
    .ScreenUpdating = False
End With

End Sub
Public Sub CloseSAPApplication()

    Shell "taskkill /F /IM saplogon.exe", vbHide
    Shell "taskkill /F /IM sapgui.exe", vbHide

End Sub
Public Function DeleteFilesInDir(ByVal sPath As String)

sFileName = Dir(sPath)
Do While sFileName <> ""
    Kill sPath & sFileName
    sFileName = Dir
Loop

End Function
Public Function getCurrentDate(ByVal sDateFormat As String, Optional sDelimiter As String) As String
Dim curMonth As Variant, curDay As Variant, sDateFromat As String

    curMonth = Month(Now())
    curDay = Day(Now())
    
    If curMonth + 1 - 1 < 10 Then
        curMonth = "0" & curMonth
    End If
    
    If curDay + 1 - 1 < 10 Then
        curDay = "0" & curDay
    End If
    
    bNotIdentified = True
    Select Case UCase(sDateFormat)
        Case Is = "EUROPEAN"
            sDateFormat = curDay & sDelimiter & curMonth & sDelimiter & Year(Now())
        Case Is = "AMERICAN"
            sDateFormat = curMonth & sDelimiter & curDay & sDelimiter & Year(Now())
        Case Is = "CHINESE"
            sDateFormat = Year(Now()) & sDelimiter & curMonth & sDelimiter & curDay
        Case Default
            bNotIdentified = False
    End Select
    
    
    getCurrentDate = sDateFormat

End Function
Public Sub openFileAllocator(sFolderPath)

Shell "explorer.exe """ & sFolderPath & """", vbNormalFocus

End Sub
Public Sub OpenInputFolder()
Dim sActualPath As String

    Let sActualPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\Paid Hours\"
    Call openFileAllocator(sActualPath)

End Sub
Public Sub openDLEFolder()
Dim sActualPath As String

    Let sActualPath = "\\usslnapp3116\doe\DigitalOperations_org\DLE"
    Call openFileAllocator(sActualPath)

End Sub
Public Sub openNewDLEFolder()
Dim sActualPath As String

    Let sActualPath = "C:\Users\" & getUserNetwork & "\Documents\DLE\Inputs\DLE File Query\"
    Call openFileAllocator(sActualPath)


End Sub
Public Function getProductionMovementsFromSAP(Optional strDateRange As String) As Boolean ' Temporarily created but not deployed nor integrated to the rest of the code in the Main Flow
Dim SAP_App As Object, SAP_Session As Object, SAPGUI As Object
Dim bExtractionStatus As Boolean, sStartDate As String, sEndDate As String

If strDateRange = "YESTERDAY" Then
    
End If




SAP_Session.findById("wnd[0]").Maximize
SAP_Session.findById("wnd[0]/tbar[0]/okcd").Text = "mb51"
SAP_Session.findById("wnd[0]").sendVKey 0
SAP_Session.findById("wnd[0]/usr/ctxtMATNR-LOW").Text = "*"
SAP_Session.findById("wnd[0]/usr/ctxtWERKS-LOW").Text = "1673"
SAP_Session.findById("wnd[0]/usr/ctxtBWART-LOW").Text = "*"
SAP_Session.findById("wnd[0]/usr/ctxtBUDAT-LOW").Text = sStartDate
SAP_Session.findById("wnd[0]/usr/ctxtBUDAT-HIGH").Text = sEndDate
SAP_Session.findById("wnd[0]/usr/ctxtCHARG-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/ctxtLIFNR-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/ctxtKUNNR-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/ctxtAUFNR-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/ctxtEBELN-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/ctxtKOSTL-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/txtMAT_KDAU-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/txtPS_PSP_P-LOW").Text = ""
SAP_Session.findById("wnd[0]/usr/txtVBELN_IM-LOW").Text = ""


SAP_Session.findById("wnd[0]/usr/ctxtBUDAT-HIGH").SetFocus
SAP_Session.findById("wnd[0]/usr/ctxtBUDAT-HIGH").caretPosition = 10
SAP_Session.findById("wnd[0]/tbar[1]/btn[8]").press
SAP_Session.findById("wnd[0]/tbar[1]/btn[48]").press
SAP_Session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").Select
SAP_Session.findById("wnd[1]/tbar[0]/btn[0]").press
SAP_Session.findById("wnd[1]/usr/ctxtDY_PATH").Text = "C:\Users\duezjaco\Downloads\"
SAP_Session.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = "MB51_EXTRACT_TEMPORARY.XLSX"
SAP_Session.findById("wnd[1]").sendVKey 0
SAP_Session.findById("wnd[0]/tbar[0]/btn[0]").press



End Function

