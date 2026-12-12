Attribute VB_Name = "mozZFunctions"


    Public UserFormResponse As String
Public SmartMsgResponse As VbMsgBoxResult
    Option Explicit




    Function SetElementBy(drv As ChromeDriver, searchBy As String, elID As String) As Selenium.WebElement
    Dim By As New Selenium.By
    
    Select Case UCase(searchBy)
    Case "ID"
        If drv.IsElementPresent(By.ID(elID)) = False Then Exit Function
        Set SetElementBy = drv.FindElementById(elID)
    Case "XPATH"
        If drv.IsElementPresent(By.xpath(elID)) = False Then Exit Function
        Set SetElementBy = drv.FindElementByXPath(elID)
    Case "CLASS"
        If drv.IsElementPresent(By.Class(elID)) = False Then Exit Function
        Set SetElementBy = drv.FindElementByClass(elID)
    Case "NAME"
            If drv.IsElementPresent(By.name(elID)) = False Then Exit Function
            Set SetElementBy = drv.FindElementByName(elID)
    Case Else
        SettingError "Error BY"
    End Select
    
    End Function

' Your original SetElementBy function (unchanged)
Function SetElementsBy(drv As ChromeDriver, searchBy As String, elID As String) As Selenium.WebElement
    Dim By As New Selenium.By
    
    Select Case UCase(searchBy)
        Case "ID"
            If drv.IsElementPresent(By.ID(elID)) = False Then Exit Function
            Set SetElementsBy = drv.FindElementById(elID)
        Case "XPATH"
            If drv.IsElementPresent(By.xpath(elID)) = False Then Exit Function
            Set SetElementsBy = drv.FindElementByXPath(elID)
        Case "CLASS"
            If drv.IsElementPresent(By.Class(elID)) = False Then Exit Function
            Set SetElementsBy = drv.FindElementByClass(elID)
        Case "NAME"
            If drv.IsElementPresent(By.name(elID)) = False Then Exit Function
            Set SetElementsBy = drv.FindElementByName(elID)
        Case Else
            SettingError "Error: Unsupported search type " & searchBy
    End Select
End Function
    Sub EnterData(drv As ChromeDriver, Keys As Selenium.Keys, elID As String, dat As Variant, searchBy As String, Optional defText As String, Optional bolClear As Boolean, Optional waitingdur As Double, Optional bolNoClick As Boolean)
    Dim el As WebElement
    Dim erCnt As Integer
    Dim typed As Integer  ' Crown: how many times the box was typed into
    Dim shownAt As Date   ' Crown 5 Nov: how long it has waited for the box to show
    
     
    If waitingdur = 0 Then waitingdur = 20
    On Error GoTo Errs

    Do
        If isEmpty(dat) Or Trim(dat) = "" Then
        Beep
        Beep
        
            ' Crown: during an automatic run, a blank answer stays blank.
            If CrownUnattended Then CrownNoteBlocker "left empty (nothing on the form): " & elID: Exit Sub
            dat = InputBox("The field '" & elID & "' cannot be empty. Please enter valid input:", "")
            If dat = vbNullString Or Trim(dat) = "" Then
                Exit Sub
            End If
        If dat = vbNullString Then
            Exit Sub
        End If
            

        Else
            Exit Do
        End If
    Loop



RET:
    
    Set el = SetElementBy(drv, searchBy, elID)
    If el Is Nothing Then GoTo Errs
    ''for scrolling
    drv.ExecuteScript "arguments[0].scrollIntoView({behavior: 'instant', block: 'center'});", el
    drv.Wait 10
    
    With el
        DoEvents
        If bolClear Then .Clear
        drv.Wait waitingdur
        ' Crown 5 Nov: waited for ever on a box that was there but never
        ' showed - the 4 Nov payment run stood still on one Verve policy and
        ' the companies after it never ran. 30 seconds, then an error the
        ' caller can carry on from.
        shownAt = Now
        Do
            DoEvents
            If (Now - shownAt) * 86400 > 30 Then On Error GoTo 0: SettingError elID & " never showed on the page (waited 30 seconds)": Exit Sub
        Loop Until .IsDisplayed
        If bolNoClick = False Then .Click
        .SendKeys Keys.Home
        .SendKeys dat
        drv.Wait waitingdur / 4
        ' Crown 22 Oct: a box that will not take what is typed (Willie Porter's
        ' Verve phone) was typed into again for ever. Five tries, then say so.
        If Trim(.value) = defText And dat <> "" Then
            typed = typed + 1
            If typed < 5 Then GoTo RET
            CrownLastAlert = "the box " & elID & " would not take '" & dat & "'"
            If CrownUnattended Then CrownNoteBlocker CrownLastAlert Else MsgBox CrownLastAlert, vbExclamation
            Exit Sub
        End If
    End With
    Exit Sub
    
    
    

Errs:
    erCnt = erCnt + 1
    If erCnt > 20 Then
        SettingError elID & " not found"
        Exit Sub
    End If
    Resume RET
End Sub




Function FindElement(drv As ChromeDriver, searchBy As String, elValue As String) As WebElement
    Dim el As WebElement
    Dim erCnt As Integer
    
    erCnt = 0 ' Error count initialization
    On Error GoTo Errs
    
    Do
        Select Case searchBy
            Case "ID"
                Set el = drv.FindElementById(elValue)
            Case "XPath"
                Set el = drv.FindElementByXPath(elValue)
            Case "CSS"
                Set el = drv.FindElementByCssSelector(elValue)
            Case "Class"
                Set el = drv.FindElementByClassName(elValue)
            Case "Name"
                Set el = drv.FindElementByName(elValue)
            Case Else
                Set el = Nothing
        End Select
        
        If Not el Is Nothing Then Exit Do ' If element is found, exit loop
    Loop While erCnt < 20
    
    Set FindElement = el
    Exit Function
    
Errs:
    erCnt = erCnt + 1
    If erCnt >= 20 Then
        If Not CrownUnattended Then MsgBox "Element not found: " & elValue, vbExclamation, "Error"
        Set FindElement = Nothing
    Else
        Resume Next
    End If
End Function

    Sub SelectDropdown(drv As ChromeDriver, Keys As Selenium.Keys, ElParent As String, ElChild As String, dat As Variant, td As Integer, searchBy As String, Optional defText As String)
    Dim el As WebElement
    Dim ElPar As WebElement
    Dim ElChi As WebElement
    Dim erCnt As Integer
    
RET:
    Set ElPar = SetElementBy(drv, searchBy, ElParent)
    If ElPar Is Nothing Then
        erCnt = erCnt + 1
        If erCnt > 20 Then
            SettingError ElParent & " not found"
        End If
        GoTo RET
    End If
    drv.FindElementById(ElParent).Click
    drv.Wait 250
    Set ElChi = SetElementBy(drv, searchBy, ElChild)
    If ElChi Is Nothing Then
        erCnt = erCnt + 1
        If erCnt > 20 Then
            SettingError ElChild & " not found"
        End If
        GoTo RET
    End If
    
    
    For Each el In ElChi.FindElementsByTag("tr")
        Debug.Print el.FindElementsByTag("td").item(td).text
        If UCase(el.FindElementsByTag("td").item(td).text) Like UCase(Trim(dat)) Then
            el.Click
            Exit For
        End If
    Next
    drv.Wait 250
    If Trim(ElPar.value) = defText Then
        erCnt = erCnt + 1
        If erCnt > 20 Then
            SettingError ElParent & " not found"
            Exit Sub
        End If
        GoTo RET
    End If
    End Sub
    
    Sub ImgLoading(drv As ChromeDriver, strEL As String, bolWhile As Boolean)
    Dim el As WebElement
    Dim erCnt As Integer
    Dim By As New Selenium.By
    
retry:
    drv.Wait 250
    If drv.IsElementPresent(By.ID(strEL)) Then
        Set el = drv.FindElementById(strEL)
    Else
        Exit Sub
    End If
    Do While el.IsDisplayed = bolWhile
        drv.Wait 250
        DoEvents
        erCnt = erCnt + 1
        If erCnt > 500 Then
            SettingError strEL & " error loading"
            Exit Sub
        End If
    Loop
    drv.Wait 250
    End Sub
    
    Sub LoopElementUntilFound(drv As ChromeDriver, strEL As String)
    Dim By As New Selenium.By
    Dim erCnt As Integer
    Dim shownAt As Date
    
    Do
        drv.Wait 200
        DoEvents
        erCnt = erCnt + 1
        If erCnt > 50 Then
            SettingError strEL & " not found"
            Exit Sub
        End If
    Loop Until drv.IsElementPresent(By.ID(strEL)) = True
    
    shownAt = Now
    Do
        DoEvents
        If (Now - shownAt) * 86400 > 30 Then SettingError strEL & " never showed on the page (waited 30 seconds)": Exit Sub   ' Crown 5 Nov
    Loop Until drv.FindElementById(strEL).IsDisplayed = True
    End Sub

    Sub LoopElementUntilFoundBYXPATH(drv As ChromeDriver, strEL As String)
    Dim By As New Selenium.By
    Dim erCnt As Integer
    Dim shownAt As Date
    Do
        drv.Wait 200
        DoEvents
        erCnt = erCnt + 1
        If erCnt > 50 Then
            SettingError strEL & " not found"
            Exit Sub
        End If
    Loop Until drv.IsElementPresent(By.xpath(strEL)) = True
    shownAt = Now
    Do
        DoEvents
        If (Now - shownAt) * 86400 > 30 Then SettingError strEL & " never showed on the page (waited 30 seconds)": Exit Sub   ' Crown 5 Nov
    Loop Until drv.FindElementByXPath(strEL).IsDisplayed = True
End Sub
    
    Sub LoopElementUntilNotFound(drv As ChromeDriver, strEL As String, Optional WaitingTime As Double)
    Dim By As New Selenium.By
    Dim erCnt As Integer
    If WaitingTime = 0 Then WaitingTime = 250
    
    Do
        drv.Wait WaitingTime
        DoEvents
        erCnt = erCnt + 1
        If erCnt > 50 Then
            SettingError strEL & " not found"
            Exit Sub
        End If
    Loop Until drv.IsElementPresent(By.ID(strEL)) = False
    
    
    End Sub
        Sub LoopElementUntilNotFoundBYXPATH(drv As ChromeDriver, strEL As String, Optional WaitingTime As Double)
    Dim By As New Selenium.By
    Dim erCnt As Integer
    If WaitingTime = 0 Then WaitingTime = 250
    
    Do
        drv.Wait WaitingTime
        DoEvents
        erCnt = erCnt + 1
        If erCnt > 70 Then
            SettingError strEL & " not found"
            Exit Sub
        End If
    Loop Until drv.IsElementPresent(By.xpath(strEL)) = False
    
    
    End Sub
    
    Function CheckIfNotMovingNextPage(drv As ChromeDriver, strEL As String) As Boolean
    Dim By As Selenium.By
    Set By = New Selenium.By
    
    If drv.IsElementPresent(By.ID(strEL)) = False Then
        CheckIfNotMovingNextPage = False
    Else
        CheckIfNotMovingNextPage = True
    End If
    
    End Function
    
    Sub SelectOption(drv As ChromeDriver, strElement As String, strOptionTag As String, strFindBy As String, strTarget As String, Optional bolFound As Boolean)
    Dim x As Long
    Dim Eloption As WebElement
    Dim element As WebElement
    Dim By As New Selenium.By
    Dim erCnt As Integer
    
    On Error GoTo Err
retry:
    bolFound = False
    Select Case UCase(strFindBy)
    Case "CLASS"
        If drv.IsElementPresent(By.Class(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByClass(strElement)
    Case "ID"
        If drv.IsElementPresent(By.ID(strElement)) = False Then GoTo Err
        Set element = drv.FindElementById(strElement)
    Case "XPATH"
        If drv.IsElementPresent(By.xpath(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByXPath(strElement)
    Case "CSS"
        If drv.IsElementPresent(By.Css(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByCss(strElement)
    Case "NAME"
        If drv.IsElementPresent(By.name(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByName(strElement)
    End Select
    
    drv.ExecuteScript "arguments[0].scrollIntoView({behavior: 'instant', block: 'center'});", element
drv.Wait 100

    ' Crown 12 Dec (Tony, Audi Q7 12778 "it gets stuck right here"): United left the
    ' vehicle's Vin# - Symbol blank after the VIN, so its CMP/COL deductible had
    ' nothing to pick from. Before a United deductible: any blank choice on that
    ' vehicle's row gets its first option, and the deductible list a moment to fill.
    If strElement Like "dbxCMPD#" And erCnt = 0 Then
        CrownUnitedFillVehRow drv, Right$(strElement, 1)
        Set element = drv.FindElementById(strElement)
    End If

    element.Click
    For Each Eloption In element.FindElementsByTag(strOptionTag)
        If UCase(Eloption.text) Like UCase(Trim(strTarget)) Then
            Eloption.Click
            bolFound = True
            drv.Wait 500
            Exit For
        End If
    Next
    ' Crown 20 Nov (Tony, Corrine Mack on National General: "it gets stuck on
    ' relationship"): a relation the site does not list - "Relative" - left the
    ' box empty and the page would not go on. Other instead, as Tony picks by hand.
    If Not bolFound And LCase$(strElement) Like "*relation*" And Len(Trim$(strTarget)) > 0 Then
        For Each Eloption In element.FindElementsByTag(strOptionTag)
            If UCase$(Trim$(Eloption.text)) = "OTHER" Then
                Eloption.Click
                bolFound = True
                drv.Wait 500
                CrownNoteBlocker "'" & Trim$(strTarget) & "' is not offered for " & strElement & " - Other chosen"
                Exit For
            End If
        Next
    End If
    element.Click
    Exit Sub
    
Err:
    erCnt = erCnt + 1
    If erCnt > 20 Then
        SettingError strElement & " not found"
        Exit Sub
    End If
    Resume retry
    
    End Sub
    
    
    
    Sub ClickElement(drv As ChromeDriver, strElement As String, strFindBy As String, Optional strSubElement As String, Optional WaitingTime As Double)
    Dim x As Long
    Dim el As WebElement
    Dim element As WebElement
    Dim By As New Selenium.By
    Dim erCnt As Integer
    
    If WaitingTime = 0 Then WaitingTime = 100
    On Error GoTo Err
retry:
    Select Case UCase(strFindBy)
    Case "CLASS"
        If drv.IsElementPresent(By.Class(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByClass(strElement)
    Case "ID"
        If drv.IsElementPresent(By.ID(strElement)) = False Then GoTo Err
        Set element = drv.FindElementById(strElement)
    Case "XPATH"
        If drv.IsElementPresent(By.xpath(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByXPath(strElement)
    Case "CSS"
        If drv.IsElementPresent(By.Css(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByCss(strElement)
    Case "NAME"
        If drv.IsElementPresent(By.name(strElement)) = False Then GoTo Err
        Set element = drv.FindElementByName(strElement)
    End Select
    
    drv.ExecuteScript "arguments[0].scrollIntoView({behavior: 'instant', block: 'center'});", element


    drv.Wait WaitingTime
    element.Click
    If strSubElement <> "" Then
        drv.Wait 100
        Set el = drv.FindElementById(strSubElement)
        el.Click
    End If
    
    On Error GoTo 0
    
    Exit Sub
    
Err:
    erCnt = erCnt + 1
    
    If erCnt > 20 Then
        SettingError strElement & " not found"
        Exit Sub
    End If
    Resume retry
    
    End Sub
    
    Function DeleteNonNumeric(txt As Variant) As Double
    Dim i As Long
    Dim newNumber As Variant
    
    For i = 1 To Len(txt)
        If AscW(Mid(txt, i, 1)) >= 48 And AscW(Mid(txt, i, 1)) <= 57 Then
            newNumber = newNumber & Mid(txt, i, 1)
        End If
    Next
    DeleteNonNumeric = newNumber
    End Function
    ' Crown: FindElementsByXPath removed - never finished, never called, and it
    ' stopped Debug > Compile.


Function IsDriverAlive(drv As ChromeDriver) As Boolean
    On Error Resume Next
    Dim tmp As String
    tmp = drv.Title
    IsDriverAlive = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function


Function stateshort(stateInput As Variant) As String
    Dim inputClean As String
    inputClean = UCase(Trim(CStr(stateInput)))
    
    Select Case inputClean
        Case "IT", "INTERNATIONAL": stateshort = "International"
        Case "CN", "CANADA": stateshort = "Canada"
        Case "AL", "ALABAMA": stateshort = "Alabama"
        Case "AK", "ALASKA": stateshort = "Alaska"
        Case "AZ", "ARIZONA": stateshort = "Arizona"
        Case "AR", "ARKANSAS": stateshort = "Arkansas"
        Case "CA", "CALIFORNIA": stateshort = "California"
        Case "CO", "COLORADO": stateshort = "Colorado"
        Case "CT", "CONNECTICUT": stateshort = "Connecticut"
        Case "DE", "DELAWARE": stateshort = "Delaware"
        Case "DC", "DISTRICT OF COLUMBIA": stateshort = "District Of Columbia"
        Case "FL", "FLORIDA": stateshort = "Florida"
        Case "GA", "GEORGIA": stateshort = "Georgia"
        Case "HI", "HAWAII": stateshort = "Hawaii"
        Case "ID", "IDAHO": stateshort = "Idaho"
        Case "IL", "ILLINOIS": stateshort = "Illinois"
        Case "IN", "INDIANA": stateshort = "Indiana"
        Case "IA", "IOWA": stateshort = "Iowa"
        Case "KS", "KANSAS": stateshort = "Kansas"
        Case "KY", "KENTUCKY": stateshort = "Kentucky"
        Case "LA", "LOUISIANA": stateshort = "Louisiana"
        Case "ME", "MAINE": stateshort = "Maine"
        Case "MD", "MARYLAND": stateshort = "Maryland"
        Case "MA", "MASSACHUSETTS": stateshort = "Massachusetts"
        Case "MI", "MICHIGAN": stateshort = "Michigan"
        Case "MN", "MINNESOTA": stateshort = "Minnesota"
        Case "MS", "MISSISSIPPI": stateshort = "Mississippi"
        Case "MO", "MISSOURI": stateshort = "Missouri"
        Case "MT", "MONTANA": stateshort = "Montana"
        Case "NE", "NEBRASKA": stateshort = "Nebraska"
        Case "NV", "NEVADA": stateshort = "Nevada"
        Case "NH", "NEW HAMPSHIRE": stateshort = "New Hampshire"
        Case "NJ", "NEW JERSEY": stateshort = "New Jersey"
        Case "NM", "NEW MEXICO": stateshort = "New Mexico"
        Case "NY", "NEW YORK": stateshort = "New York"
        Case "NC", "NORTH CAROLINA": stateshort = "North Carolina"
        Case "ND", "NORTH DAKOTA": stateshort = "North Dakota"
        Case "OH", "OHIO": stateshort = "Ohio"
        Case "OK", "OKLAHOMA": stateshort = "Oklahoma"
        Case "OR", "OREGON": stateshort = "Oregon"
        Case "PA", "PENNSYLVANIA": stateshort = "Pennsylvania"
        Case "RI", "RHODE ISLAND": stateshort = "Rhode Island"
        Case "SC", "SOUTH CAROLINA": stateshort = "South Carolina"
        Case "SD", "SOUTH DAKOTA": stateshort = "South Dakota"
        Case "TN", "TENNESSEE": stateshort = "Tennessee"
        Case "TX", "TEXAS": stateshort = "Texas"
        Case "UT", "UTAH": stateshort = "Utah"
        Case "VT", "VERMONT": stateshort = "Vermont"
        Case "VA", "VIRGINIA": stateshort = "Virginia"
        Case "WA", "WASHINGTON": stateshort = "Washington"
        Case "WV", "WEST VIRGINIA": stateshort = "West Virginia"
        Case "WI", "WISCONSIN": stateshort = "Wisconsin"
        Case "WY", "WYOMING": stateshort = "Wyoming"
        Case Else: stateshort = ""
    End Select
End Function

Sub RenameMostRecentFile(customName As String)
    Dim fso As Object
    Dim folder As Object, file As Object
    Dim newestFile As Object
    Dim downloadFolder As String
    Dim newFileName As String
    Dim latestTime As Date
    Dim fileExtension As String

    downloadFolder = Environ("USERPROFILE") & "\Downloads\"

    Set fso = CreateObject("Scripting.FileSystemObject")

    Set folder = fso.GetFolder(downloadFolder)

    latestTime = #1/1/1900#
    Set newestFile = Nothing

    For Each file In folder.Files
        If file.DateLastModified > latestTime Then
            Set newestFile = file
            latestTime = file.DateLastModified
        End If
    Next file
    
    If Not newestFile Is Nothing Then

        fileExtension = fso.GetExtensionName(newestFile.Path)
        If fileExtension <> "" Then fileExtension = "." & fileExtension


        newFileName = customName & "_" & Format(latestTime, "yyyyMMdd_HHmmss") & fileExtension
        
        fso.MoveFile newestFile.Path, folder.Path & "\" & newFileName
        Debug.Print "File renamed successfully: " & newFileName
    Else
        Debug.Print "No files found in the Downloads folder."
    End If
End Sub

Sub RenameMostReceqerdntFile(customName As String)
    Dim fso As Object
    Dim folder As Object, file As Object
    Dim newestFile As Object
    Dim downloadFolder As String
    Dim newFileName As String
    Dim latestTime As Date
    Dim fileExtension As String
    Dim fileFound As Boolean
    
    downloadFolder = Environ("USERPROFILE") & "\Downloads\"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(downloadFolder) Then
        Debug.Print "Downloads folder not found!"
        Exit Sub
    End If
    
    Set folder = fso.GetFolder(downloadFolder)
    
    latestTime = #1/1/1900#
    Set newestFile = Nothing
    fileFound = False
    
    ' ? Find the most recent CSV OR XLSX file
    For Each file In folder.Files
        Dim ext As String
        ext = LCase(fso.GetExtensionName(file.name))
        
        ' Check if it's a CSV or XLSX file
        If ext = "csv" Or ext = "xlsx" Or ext = "xls" Then
            If file.DateLastModified > latestTime Then
                Set newestFile = file
                latestTime = file.DateLastModified
                fileFound = True
            End If
        End If
    Next file
    
    If Not newestFile Is Nothing Then
        ' ? Only rename if it doesn't already have the custom name
        If InStr(1, newestFile.name, "UAIG_PAYMENTDUE", vbTextCompare) = 0 Then
            fileExtension = fso.GetExtensionName(newestFile.Path)
            If fileExtension <> "" Then fileExtension = "." & fileExtension
            
            newFileName = customName & "_" & Format(latestTime, "yyyyMMdd_HHmmss") & fileExtension
            
            On Error Resume Next
            fso.MoveFile newestFile.Path, folder.Path & "\" & newFileName
            If Err.Number = 0 Then
                Debug.Print "File renamed successfully: " & newFileName
            Else
                Debug.Print "Failed to rename: " & Err.Description
            End If
            On Error GoTo 0
        Else
            Debug.Print "File already renamed: " & newestFile.name
        End If
    Else
        Debug.Print "No CSV or Excel file found in Downloads folder."
    End If
End Sub



Function SmartMsgBox(msgText As String, msgType As VbMsgBoxStyle, Optional msgTitle As String = "Message") As VbMsgBoxResult
    SmartMsgResponse = 0

    ' Crown: during an automatic run nobody is there to press OK - answer
    ' straight away, the same as the 5-minute timeout below would.
    If CrownUnattended Then
        If InStr(1, msgText, "successfully", vbTextCompare) = 0 Then CrownNoteBlocker "box skipped: " & Left$(msgText, 150)
        SmartMsgBox = 0
        Exit Function
    End If

    Select Case msgType And &HF
        Case vbYesNo
            frmYesNo.lblMessage.Caption = msgText
            frmYesNo.Caption = msgTitle
            frmYesNo.Show vbModeless
        Case vbOKCancel
            frmOkCancel.lblMessage.Caption = msgText
            frmOkCancel.Caption = msgTitle
            frmOkCancel.Show vbModeless
        Case vbOKOnly   ' Exclamation with OK only, modeless form
            frmOk.lblMessage.Caption = msgText
            frmOk.Caption = msgTitle
            frmOk.Show vbModeless
        Case Else
            MsgBox "Unsupported button type", vbCritical
            SmartMsgBox = vbCancel
            Exit Function
    End Select

    ' Crown 20 Nov: the box opened behind Chrome, so nobody saw it and the macro
    ' gave up after five minutes (National General driver 2). Now it comes to the front.
    CrownFormOnTop msgTitle

    ' Wait until user responds
    Dim t As Double: t = Timer
    Do While SmartMsgResponse = 0
        DoEvents
        If Timer - t > 300 Then Exit Do ' Optional timeout after 5 minutes
    Loop

    SmartMsgBox = SmartMsgResponse
End Function
Public Function PersonalInputBox(prompt As String, _
                               Optional defaultValue As String = "") As String

    frmInput.lblMsg.Caption = prompt
    frmInput.txtInput.text = defaultValue
    frmInput.result = ""

    frmInput.Show vbModal      ' ALWAYS on top and stable

    PersonalInputBox = frmInput.result
End Function




