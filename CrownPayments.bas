Attribute VB_Name = "CrownPayments"
Option Explicit

' =====================================================================
' Crown Superior - payment information, both directions
' ---------------------------------------------------------------------
' Needs the CrownAPI module to be imported as well; the key is shared.
'
' Two things live here.
'
'   CrownUploadPaymentsDue
'       Takes the UploadPaymentdue sheet exactly as it is today and writes
'       every row straight onto the website. No browser, no logging in,
'       no searching the policy list, no form validation to argue with.
'       Works for every carrier, not just one.
'
'   CrownUaigPaymentDue
'       Works through OUR United Auto policies - the list comes from the
'       website, not from whichever UAIG report happens to be in front of
'       it - looks each policy up in Policy Inquiry, reads what is owed,
'       and writes it to the CrownPayments sheet AND back to the website.
'
' The website is the record. The Google Sheet reads the website on its
' own about once an hour, so anything written here reaches the phone
' system without anybody exporting or uploading anything.
' =====================================================================

' The columns on UploadPaymentdue, as it already is.
' A term cancelled or expired longer ago than this is of no use to anyone.
Private Const UAIG_STALE_DAYS As Long = 60

' Which copy of this file is in the workbook. Run CrownVersion to see it.
Public Const CROWN_PAYMENTS_VERSION As String = "23 Nov - Verve: a number not found is tried with GAH / GAF / GAI"

' The boxes and labels on Verve's own pages, named once so a change on
' their side is one line here rather than a hunt through the code.
Private Const VERVE_LOOKUP_BOX As String = "QuickPolicyLookupControl_NumberInsCombo_I"
Private Const VERVE_LOOKUP_GO As String = "QuickPolicyLookupControl_FireLookupImageButton"
Private Const VERVE_SIGNIN_BOX As String = "LoginControl_LoginNameTextBox"
Private Const VERVE_BILLING_TAB As String = "//*[@id='TabBar']/ul/li[5]/div/a"
Private Const VERVE_ACTIVITY As String = "P_L_v212w3_t4_ActivityStringInsLabel"
Private Const VERVE_DUE_DATE As String = "P_L_v212w3_t4_DueDateInsLabel"
Private Const VERVE_BALANCE As String = "P_L_v212w3_t4_CurrentBalanceInsLabel"

' The Amount Due report, which is the only place Verve says what a policy's
' status is. The way to it is his, from ScrapeVervePaymentdue.
Private Const VERVE_TOOLS_MENU As String = "AgencyToolsMenu"
Private Const VERVE_REPORTS_LINK As String = "/html/body/form/div[5]/div[2]/div/table/tbody/tr/td[1]/div[1]/div[5]/div/table[2]/tbody/tr/td[2]/a"
Private Const VERVE_AMOUNT_DUE As String = "P_L_OnlineReportsListForm_OnlineReportsdxGridView_DXCBtn13Img"
Private Const VERVE_RPT_ACTIVE As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl04_ctl03_ddValue"
Private Const VERVE_RPT_START As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl04_ctl05_txtValue"
Private Const VERVE_RPT_COMPANY As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl04_ctl09_ddValue"
Private Const VERVE_RPT_DETAIL As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl04_ctl19_rbTrue"
Private Const VERVE_RPT_RUN As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl04_ctl00"
Private Const VERVE_RPT_EXPORT As String = "ctl00_P_L_ReportDisplayForm_ReportViewer1_ctl05_ctl04_ctl00_ButtonImgDown"

' How long a policy has to have been cancelled before we stop asking about
' it. His words: "Policies that have been cancelled for 60 days do not have
' to be accounted for."
Private Const CANCELLED_LONG_ENOUGH As Long = 60

' How long a policy Verve showed as long finished is left alone before it
' is looked at once more - in case it was reinstated.
Private Const VERVE_REST_DAYS As Long = 30

' How many policies in a row may fail to open before something is done
' about it. Three is comfortably more than a run of genuinely unknown
' policy numbers; eight means the site is not answering at all.
Private Const CONSECUTIVE_BEFORE_RELOAD As Long = 3
Private Const CONSECUTIVE_BEFORE_GIVING_UP As Long = 8

' How many times to look for the Future table before believing it is not
' there, and how many pages to write down in full when it is not. Ten
' pages is plenty to see a pattern and few enough that the sheet stays
' readable and the run stays quick.
Private Const FUTURE_LOOKS As Long = 3
Private Const PAGES_TO_WRITE_DOWN As Long = 10

Private Const COL_POLICY As Long = 1     ' A  Policy Number
Private Const COL_SITE As Long = 2       ' B  Website (the carrier)
Private Const COL_FIRST As Long = 3      ' C  First Name
Private Const COL_LAST As Long = 4       ' D  Last Name
Private Const COL_CANCEL As Long = 5     ' E  Cancel Date
Private Const COL_AMOUNT As Long = 6     ' F  Amount Due
Private Const COL_DUE As Long = 7        ' G  Due Date
Private Const COL_STATUS As Long = 8     ' H  Status


' ---------------------------------------------------------------------
' Our policies, from the website
' ---------------------------------------------------------------------

' Every policy the website holds, as a lookup: the digits of the policy
' number -> the record number to write back to.
'
' Digits only, because the same policy is written "GAI 100001",
' "GAI100002" and "GAI - 100003" in different records, and the carriers
' ask for it as a number anyway.
'
' carrier is optional. "United Auto", "UAIG" and "United" all mean the
' same insurer to the website.
Public Function CrownPolicyRows(Optional ByVal carrier As String = "") As Collection
    Dim csv As String, body As String, lines() As String, parts() As String
    Dim rows As New Collection
    Dim i As Long

    ' Built with a plain If, not IIf: IIf works out BOTH of its answers
    ' before choosing one, so the carrier would be encoded even when there
    ' is no carrier to encode.
    body = CrownBody("policylist")
    If Len(carrier) > 0 Then body = body & "&carrier=" & CrownEnc(carrier)

    csv = CrownPost(body)

    If Len(csv) = 0 Then
        CrownPayBox "The website did not answer. Check your internet, then run CrownTestConnection.", _
               vbExclamation, "Crown Superior"
        Set CrownPolicyRows = rows
        Exit Function
    End If

    If Left$(csv, 5) = "error" Then
        CrownPayBox "The website answered: " & csv, vbExclamation, "Crown Superior"
        Set CrownPolicyRows = rows
        Exit Function
    End If

    lines = Split(Replace(csv, vbCrLf, vbLf), vbLf)

    For i = 1 To UBound(lines)                    ' 0 is the header
        If Len(Trim$(lines(i))) > 0 Then
            parts = CrownSplitCsvLine(lines(i))

            ' 0 record number, 2 policy number, 3 carrier, 4 first, 5 last
            If UBound(parts) >= 5 Then rows.Add parts
        End If
    Next i

    Set CrownPolicyRows = rows
End Function

' Which copies of the two modules are in this workbook.
'
' File > Import does NOT replace a module of the same name, so a file can
' be imported and the old one still be the one that runs. Two days went on
' a fault that had been fixed a week earlier because neither of us could
' answer this question without a screenshot of the code.
'
' CrownAPI is asked for by name rather than called directly, so that an old
' CrownAPI reports itself as old instead of stopping the whole project from
' compiling.
Public Sub CrownVersion()
    Dim apiStamp As String

    On Error Resume Next
    apiStamp = CStr(Application.Run("CrownApiStamp"))
    On Error GoTo 0

    If Len(Trim$(apiStamp)) = 0 Then
        apiStamp = "an OLD copy." & vbCrLf & vbCrLf & _
                   "Right-click CrownAPI in the list on the left, Remove CrownAPI, " & _
                   "say No when it offers to export it, then File, Import File and " & _
                   "pick the new one. Importing on top of it does not replace it."
    End If

    CrownPayBox "CrownPayments is " & CROWN_PAYMENTS_VERSION & vbCrLf & vbCrLf & _
           "CrownAPI is " & apiStamp, vbInformation, "Crown Superior"
End Sub

' The policies, by the digits in their policy number.
Public Function CrownPolicyIndex(Optional ByVal carrier As String = "") As Object
    Dim rows As Collection, parts As Variant
    Dim index As Object
    Dim digits As String

    Set index = CreateObject("Scripting.Dictionary")
    Set rows = CrownPolicyRows(carrier)

    For Each parts In rows
        digits = CrownDigits(parts(2))

        ' The list comes back newest first, so the first one seen for a
        ' number is the newest record with it.
        If Len(digits) > 0 And Not index.Exists(digits) Then
            index.Add digits, parts(0)
        End If
    Next parts

    Set CrownPolicyIndex = index
End Function

' The policy number in a cell, as it was really typed.
'
' A long one like 100332072503 is held by Excel as a number and comes
' back from CStr as "1.00332072503E+11", which has no policy number in
' it at all. Formatting it as a plain integer gets the digits back.
' Takes the cell itself, not its contents: passing a Range into a Variant
' hands over the value, and a value has no .Value to read.
Public Function CrownCellText(ByVal cell As Range) As String
    Dim value As Variant

    value = cell.value

    If IsEmpty(value) Then Exit Function

    If IsNumeric(value) And Not IsDate(value) Then
        If value = Int(value) And Abs(value) < 1E+15 Then
            CrownCellText = Format$(value, "0")
            Exit Function
        End If
    End If

    CrownCellText = Trim$(CStr(value))
End Function

' The digits in a policy number, and nothing else.
Public Function CrownDigits(ByVal text As String) As String
    Dim i As Long, ch As String, out As String

    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If ch >= "0" And ch <= "9" Then out = out & ch
    Next i

    CrownDigits = out
End Function

' The website wants MM-DD-YYYY. Anything it cannot read is sent through
' untouched rather than turned into today by accident.
Private Function CrownDate(ByVal value As Variant) As String
    If Trim$(CStr(value)) = "" Then Exit Function

    If IsDate(value) Then
        CrownDate = Format$(CDate(value), "mm-dd-yyyy")
    Else
        CrownDate = Trim$(CStr(value))
    End If
End Function


' ---------------------------------------------------------------------
' 1. The upload sheet, straight onto the website
' ---------------------------------------------------------------------

Public Sub CrownUploadPaymentsDue()
    Dim wsUpload As Worksheet, wsLog As Worksheet
    Dim rows As Collection, parts As Variant
    Dim byNumber As Object, byName As Object
    Dim lastRow As Long, i As Long, logRow As Long
    Dim policyText As String, digits As String, tail As String
    Dim recordId As String, matchedOn As String, note As String
    Dim carrier As String, nameKey As String, answer As String
    Dim done As Long, missing As Long, refused As Long
    Dim names As Variant, values As Variant
    Dim candidates As Variant, j As Long

    On Error Resume Next
    Set wsUpload = ThisWorkbook.Worksheets("UploadPaymentdue")
    On Error GoTo 0

    If wsUpload Is Nothing Then
        CrownPayBox "There is no UploadPaymentdue sheet in this workbook.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    Set rows = CrownPolicyRows()
    If rows.Count = 0 Then Exit Sub

    ' Two ways of finding a record: by the digits in the policy number, and
    ' by the customer's name. The numbers on this sheet are the carrier's,
    ' and the carrier issues a new one on a rewrite, so a policy we hold can
    ' easily be under a different number here.
    Set byNumber = CreateObject("Scripting.Dictionary")
    Set byName = CreateObject("Scripting.Dictionary")

    For Each parts In rows
        digits = CrownDigits(parts(2))
        If Len(digits) > 0 And Not byNumber.Exists(digits) Then byNumber.Add digits, parts

        nameKey = UCase$(Trim$(parts(4)) & "|" & Trim$(parts(5)))

        If Len(Replace(nameKey, "|", "")) > 0 Then
            If byName.Exists(nameKey) Then
                candidates = byName(nameKey)
                ReDim Preserve candidates(UBound(candidates) + 1)
                candidates(UBound(candidates)) = parts
                byName(nameKey) = candidates
            Else
                byName.Add nameKey, Array(parts)
            End If
        End If
    Next parts

    Set wsLog = CrownSheet("CrownUploadLog")
    wsLog.Cells.ClearContents
    wsLog.Columns(1).NumberFormat = "@"          ' policy numbers are text, not sums
    wsLog.Range("A1:K1").value = Array("Policy Number", "Website", "First Name", "Last Name", _
                                       "Cancel Date", "Amount Due", "Due Date", "Status", _
                                       "When", "Matched on", "What happened")
    logRow = 2

    lastRow = wsUpload.Cells(wsUpload.rows.Count, COL_POLICY).End(xlUp).row

    For i = 2 To lastRow
        policyText = CrownCellText(wsUpload.Cells(i, COL_POLICY))

        If Len(Trim$(policyText)) > 0 Then
            digits = CrownDigits(policyText)
            carrier = Trim$(CStr(wsUpload.Cells(i, COL_SITE).value))
            nameKey = UCase$(Trim$(CStr(wsUpload.Cells(i, COL_FIRST).value)) & "|" & _
                             Trim$(CStr(wsUpload.Cells(i, COL_LAST).value)))
            recordId = ""
            matchedOn = ""
            note = ""

            ' 1. the whole policy number
            If byNumber.Exists(digits) Then
                parts = byNumber(digits)
                recordId = parts(0)
                matchedOn = "policy number"
            End If

            ' 2. the part after the last hyphen, which is what the old macro
            '    searched on for United Auto
            If Len(recordId) = 0 And InStr(policyText, "-") > 0 Then
                tail = CrownDigits(Mid$(policyText, InStrRev(policyText, "-") + 1))

                If Len(tail) > 0 And byNumber.Exists(tail) Then
                    parts = byNumber(tail)
                    recordId = parts(0)
                    matchedOn = "end of the policy number"
                End If
            End If

            ' 3. the customer's name, and only when it points at one policy
            If Len(recordId) = 0 And byName.Exists(nameKey) Then
                candidates = byName(nameKey)
                note = ""

                For j = LBound(candidates) To UBound(candidates)
                    parts = candidates(j)

                    If Len(carrier) = 0 Or CrownSameCarrier(carrier, CStr(parts(3))) Then
                        If Len(recordId) = 0 Then
                            recordId = parts(0)
                            matchedOn = "name"
                            If Len(carrier) > 0 Then matchedOn = "name and carrier"
                        Else
                            ' more than one - too risky to pick
                            recordId = ""
                            matchedOn = ""
                            note = "That name has more than one policy here: "
                            Exit For
                        End If
                    End If
                Next j

                If Len(note) > 0 Then
                    For j = LBound(candidates) To UBound(candidates)
                        parts = candidates(j)
                        note = note & parts(0) & " " & parts(2) & " (" & parts(3) & ")  "
                    Next j
                End If
            End If

            wsLog.Cells(logRow, 1).value = policyText
            wsLog.Cells(logRow, 2).value = wsUpload.Cells(i, COL_SITE).value
            wsLog.Cells(logRow, 3).value = wsUpload.Cells(i, COL_FIRST).value
            wsLog.Cells(logRow, 4).value = wsUpload.Cells(i, COL_LAST).value
            wsLog.Cells(logRow, 5).value = wsUpload.Cells(i, COL_CANCEL).value
            wsLog.Cells(logRow, 6).value = wsUpload.Cells(i, COL_AMOUNT).value
            wsLog.Cells(logRow, 7).value = wsUpload.Cells(i, COL_DUE).value
            wsLog.Cells(logRow, 8).value = wsUpload.Cells(i, COL_STATUS).value
            wsLog.Cells(logRow, 9).value = Now
            wsLog.Cells(logRow, 10).value = matchedOn

            If Len(recordId) = 0 Then
                If Len(note) = 0 Then note = "No policy on the website with that number or that name"
                wsLog.Cells(logRow, 11).value = note
                missing = missing + 1
            Else
                names = Array("Web_pymnt_due", "updated_due_date", "updated_cancel_date", _
                              "Status_", "Update_due_dates", "Last_Updated")
                values = Array(Trim$(CStr(wsUpload.Cells(i, COL_AMOUNT).value)), _
                               CrownDate(wsUpload.Cells(i, COL_DUE).value), _
                               CrownDate(wsUpload.Cells(i, COL_CANCEL).value), _
                               Trim$(CStr(wsUpload.Cells(i, COL_STATUS).value)), _
                               "Yes", _
                               Format$(Now, "mm-dd-yyyy hh:mm AM/PM"))

                answer = CrownApiUpdate(CROWN_FORM_POLICY, CLng(recordId), names, values)

                If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
                    wsLog.Cells(logRow, 11).value = "Written to record " & recordId
                    done = done + 1
                ElseIf Len(Trim$(answer)) = 0 Then
                    wsLog.Cells(logRow, 11).value = "The website did not answer - try this row again"
                    refused = refused + 1
                Else
                    wsLog.Cells(logRow, 11).value = "Refused: " & answer
                    refused = refused + 1
                End If
            End If

            logRow = logRow + 1
        End If
    Next i

    wsLog.Columns("A:K").AutoFit
    wsLog.Activate

    CrownPayBox done & " policy record(s) updated on the website." & vbCrLf & _
           missing & " could not be matched to a policy there." & vbCrLf & _
           refused & " were refused or did not go through." & vbCrLf & vbCrLf & _
           "The CrownUploadLog sheet says what happened to every row, and how each " & _
           "one was matched." & vbCrLf & vbCrLf & _
           "The Google Sheet picks the changes up within the hour on its own.", _
           vbInformation, "Crown Superior"
End Sub

' Two ways of writing the same insurer. Loose on purpose: the sheet says
' "United Au" or "UAIG" where the website says "United Auto".
Public Function CrownSameCarrier(ByVal a As String, ByVal b As String) As Boolean
    Dim x As String, y As String

    x = UCase$(Trim$(a))
    y = UCase$(Trim$(b))

    If Len(x) = 0 Or Len(y) = 0 Then
        CrownSameCarrier = True
        Exit Function
    End If

    If x = y Then
        CrownSameCarrier = True
        Exit Function
    End If

    If InStr(1, y, x, vbTextCompare) = 1 Or InStr(1, x, y, vbTextCompare) = 1 Then
        CrownSameCarrier = True
        Exit Function
    End If

    If (InStr(1, x, "UNITED", vbTextCompare) > 0 Or InStr(1, x, "UAIG", vbTextCompare) > 0) _
       And InStr(1, y, "UNITED", vbTextCompare) > 0 Then
        CrownSameCarrier = True
        Exit Function
    End If

    If (InStr(1, x, "VERVE", vbTextCompare) > 0 Or InStr(1, x, "TRISURA", vbTextCompare) > 0) _
       And (InStr(1, y, "VERVE", vbTextCompare) > 0 Or InStr(1, y, "TRISURA", vbTextCompare) > 0) Then
        CrownSameCarrier = True
        Exit Function
    End If

    CrownSameCarrier = False
End Function


' ---------------------------------------------------------------------
' 2. United Auto, policy by policy, from OUR list
' ---------------------------------------------------------------------

' ---------------------------------------------------------------------
' 2. United Auto, one policy at a time - renewals included
' ---------------------------------------------------------------------
'
' Policy Inquiry does not always go straight to a policy. When a policy
' has been renewed, United holds more than one term under it and answers
' with a list instead - "Policy Inquiry Result", a line per term, each
' with its own number, its own effective date and its own status. The
' newer term is given a new number: usually the old one with 10 in front
' of it, sometimes a number with nothing in common with it at all.
'
' That list is why four policies came back empty last time. This reads
' it, takes the term with the newest effective date - ignoring anything
' cancelled or expired more than two months ago - and opens that one.
'
' Where the newer number is not on our website at all, the policy has
' been renewed without us knowing. Those are gathered up and offered at
' the end as new policy records: a copy of the one we hold, with the new
' number, the new dates and "Renewal" as the description. Nothing is
' created without being listed and agreed to first.

' A date the way United writes it, as something that can be compared.
'
' It writes them two ways on the same screen depending on where you are:
' 02/23/2026 on one, 2026-02-23 on another. Four digits at the front is
' the year, so month and day follow it; anything else is month first, the
' American way. Zero for anything that is not a date at all, so a blank
' or an "N/A" sorts below every real date instead of above them.
Public Function CrownUsDate(ByVal text As String) As Double
    Dim parts() As String
    Dim d As Long, m As Long, y As Long

    text = Trim$(Replace(Replace(text, "-", "/"), ".", "/"))
    If Len(text) = 0 Then Exit Function

    parts = Split(text, "/")
    If UBound(parts) <> 2 Then Exit Function

    If Len(Trim$(parts(0))) = 4 Then
        y = Val(parts(0))
        m = Val(parts(1))
        d = Val(parts(2))
    Else
        m = Val(parts(0))
        d = Val(parts(1))
        y = Val(parts(2))
    End If

    If y < 100 Then y = 2000 + y
    If m < 1 Or m > 12 Then Exit Function
    If d < 1 Or d > 31 Then Exit Function
    If y < 1900 Or y > 2200 Then Exit Function

    On Error Resume Next
    CrownUsDate = CDbl(DateSerial(y, m, d))
End Function

' Which column holds what. Found by its heading rather than by counting,
' because the order of them is the carrier's business, not ours.
'
' notThis keeps "Policy Status" from answering to a search for "polic".
' A heading that has both words in it is tried only when nothing else
' matches, so a report with a Policy Status column and no policy number
' column still finds something rather than nothing.
Private Function CrownColumnOf(ByRef header() As String, ByVal wanted As String, _
                               Optional ByVal notThis As String = "") As Long
    Dim i As Long
    Dim fallback As Long

    CrownColumnOf = -1
    fallback = -1

    For i = LBound(header) To UBound(header)
        If InStr(1, header(i), wanted, vbTextCompare) > 0 Then
            If Len(notThis) = 0 Or InStr(1, header(i), notThis, vbTextCompare) = 0 Then
                CrownColumnOf = i
                Exit Function
            End If

            If fallback < 0 Then fallback = i
        End If
    Next i

    CrownColumnOf = fallback
End Function

' The result table as plain text: rows separated by ~, cells by |.
'
' The page is several tables deep inside one another and every one of
' them contains the words we are looking for, so the smallest one that
' does is the real table.
Private Function CrownUaigListScript() As String
    CrownUaigListScript = _
        "var best=null,bl=0,tabs=document.getElementsByTagName('table');" & _
        "for(var i=0;i<tabs.length;i++){var t=tabs[i],x=t.innerText||'';" & _
        "if(x.indexOf('Term Effective Date')<0)continue;" & _
        "if(best===null||x.length<bl){best=t;bl=x.length;}}" & _
        "if(!best)return '';var out=[];" & _
        "for(var r=0;r<best.rows.length;r++){var cs=best.rows[r].cells,line=[];" & _
        "for(var c=0;c<cs.length;c++){line.push((cs[c].innerText||'')" & _
        ".replace(/[|~]/g,' ').replace(/\s+/g,' ').replace(/^ /,'').replace(/ $/,''));}" & _
        "out.push(line.join('|'));}return out.join('~');"
End Function

' Open one line of that list, by clicking its policy number where it sits
' rather than searching again - searching again only brings the list back.
Private Function CrownUaigClickScript(ByVal rowIndex As Long) As String
    CrownUaigClickScript = _
        "var best=null,bl=0,tabs=document.getElementsByTagName('table');" & _
        "for(var i=0;i<tabs.length;i++){var t=tabs[i],x=t.innerText||'';" & _
        "if(x.indexOf('Term Effective Date')<0)continue;" & _
        "if(best===null||x.length<bl){best=t;bl=x.length;}}" & _
        "if(!best)return 'no table';var row=best.rows[" & rowIndex & "];" & _
        "if(!row)return 'no row';var a=row.getElementsByTagName('a')[0];" & _
        "if(!a)return 'no link';a.click();return 'clicked';"
End Function

' Are we looking at one policy, or still at the list?
Private Function CrownUaigOnPolicy(ByVal drv As ChromeDriver) As Boolean
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "var t=document.body?(document.body.innerText||''):'';" & _
        "return (document.getElementById('CURAMTDUE')" & _
        "||t.indexOf('Policy Status')>=0)?'1':'0';")
    On Error GoTo 0

    CrownUaigOnPolicy = (answer = "1")
End Function

' The line of the list to act on.
'
' "policies with a newer effective date in almost every case will be the
' policy to consider" - so the newest effective date wins, and anything
' cancelled or expired more than two months ago is passed over.
'
' Answers the row number to click, or 0 for nothing usable.
Private Function CrownUaigPickRow(ByVal listText As String, _
                                  ByRef bestNumber As String, ByRef bestEff As String, _
                                  ByRef bestExp As String, ByRef bestStatus As String, _
                                  ByRef note As String) As Long
    Dim rows() As String, header() As String, cells() As String
    Dim colPolicy As Long, colEff As Long, colExp As Long, colStatus As Long
    Dim r As Long, best As Long, skipped As Long
    Dim eff As Double, expiry As Double, bestEffOn As Double
    Dim status As String

    bestNumber = ""
    bestEff = ""
    bestExp = ""
    bestStatus = ""

    rows = Split(listText, "~")
    If UBound(rows) < 1 Then Exit Function          ' a heading and nothing under it

    header = Split(rows(0), "|")
    colPolicy = CrownColumnOf(header, "Policy No")
    colEff = CrownColumnOf(header, "Term Effective")
    colExp = CrownColumnOf(header, "Term Expiration")
    colStatus = CrownColumnOf(header, "Status")

    If colPolicy < 0 Or colEff < 0 Then
        note = "the list did not have the columns expected"
        Exit Function
    End If

    For r = 1 To UBound(rows)
        cells = Split(rows(r), "|")

        If UBound(cells) >= colPolicy And UBound(cells) >= colEff Then
            status = ""
            If colStatus >= 0 And UBound(cells) >= colStatus Then status = cells(colStatus)

            eff = CrownUsDate(cells(colEff))
            expiry = 0
            If colExp >= 0 And UBound(cells) >= colExp Then expiry = CrownUsDate(cells(colExp))

            ' Long gone. Skipped whatever its dates say about being newest.
            If (InStr(1, status, "cancel", vbTextCompare) > 0 _
                Or InStr(1, status, "expire", vbTextCompare) > 0) _
               And expiry > 0 And expiry < CDbl(Date) - UAIG_STALE_DAYS Then
                skipped = skipped + 1
            ElseIf Len(Trim$(cells(colPolicy))) > 0 And eff >= bestEffOn Then
                bestEffOn = eff
                best = r
                bestNumber = Trim$(cells(colPolicy))
                bestEff = Trim$(cells(colEff))
                bestStatus = Trim$(status)
                If colExp >= 0 And UBound(cells) >= colExp Then bestExp = Trim$(cells(colExp))
            End If
        End If
    Next r

    If best > 0 Then
        note = UBound(rows) & " terms on United; took " & bestNumber & " effective " & bestEff
        If UBound(rows) = 1 Then note = "one term on United; took " & bestNumber & " effective " & bestEff
        If skipped > 0 Then note = note & "; " & skipped & " long expired"
    ElseIf skipped > 0 Then
        note = "all " & skipped & " terms cancelled or expired more than two months ago"
    End If

    CrownUaigPickRow = best
End Function


' The workbook's memory of policies Verve showed as long finished:
' VerveFinished sheet, A policy number, B why, C when it was seen.
Private Function CrownVerveFinishedList() As Object
    Dim d As Object, ws As Worksheet, r As Long, last As Long

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("VerveFinished")
    On Error GoTo 0

    If Not ws Is Nothing Then
        last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

        For r = 2 To last
            If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
                d(Trim$(CStr(ws.Cells(r, 1).Value))) = Array(CStr(ws.Cells(r, 2).Value), ws.Cells(r, 3).Value)
            End If
        Next r
    End If

    Set CrownVerveFinishedList = d
End Function

' True when this policy was seen long finished less than VERVE_REST_DAYS ago.
Private Function CrownVerveRests(ByVal d As Object, ByVal policyNo As String, ByRef why As String) As Boolean
    Dim item As Variant

    why = ""
    If d Is Nothing Then Exit Function
    If Not d.Exists(Trim$(policyNo)) Then Exit Function

    item = d(Trim$(policyNo))

    If Not IsDate(item(1)) Then Exit Function
    If CDate(item(1)) < Date - VERVE_REST_DAYS Then Exit Function

    why = item(0) & " (seen " & Format$(CDate(item(1)), "m/d/yyyy") & ", looked at again after " & _
          Format$(CDate(item(1)) + VERVE_REST_DAYS, "m/d/yyyy") & ")"
    CrownVerveRests = True
End Function

' Write it down (or refresh the date if it is already there).
' The terms on Verve's Policy History tab that lie between the website's
' term (ending siteEnds) and the current one (starting curEff): "GAF20054225
' 05/22/2025 - 11/22/2025; ...". Opens the tab; "" when there are none or
' the tab cannot be read - never a guess.
Private Function CrownVerveTermsBetween(ByVal drv As ChromeDriver, ByVal siteEnds As Double, _
                                        ByVal curEff As Double, ByVal policyNo As String) As String
    Dim r As String, rows() As String, f() As String, i As Long, started As Date
    Dim eff As Double, exp As Double, said As String, seen As String

    If siteEnds = 0 Or curEff = 0 Then Exit Function

    On Error Resume Next
    r = CStr(drv.ExecuteScript( _
        "var t=[].slice.call(document.querySelectorAll('a,span,li,div,td')).filter(function(x){" & _
        "return x.getClientRects().length&&(x.innerText||'').trim()==='Policy History'&&" & _
        "![].some.call(x.children,function(k){return (k.innerText||'').trim()==='Policy History';});});" & _
        "if(!t.length)return 'none';var o=document.querySelectorAll('[data-crown-hist]');" & _
        "for(var i=0;i<o.length;i++)o[i].removeAttribute('data-crown-hist');" & _
        "t[0].setAttribute('data-crown-hist','1');return 'ok';"))
    If r <> "ok" Then Exit Function

    drv.FindElementByCss("[data-crown-hist]").Click
    On Error GoTo 0

    ' The history table: Type, T-Eff, T-Exp by their headings. "Previous
    ' Policy History" ticked when it is not, so the earlier terms show.
    started = Now
    Do
        drv.Wait 800
        DoEvents
        On Error Resume Next
        r = CStr(drv.ExecuteScript( _
            "var cb=[].slice.call(document.querySelectorAll('label,span,td')).filter(function(x){return /^Previous Policy History$/.test((x.innerText||'').trim());})[0];" & _
            "if(cb){var box=cb.querySelector('input')||(cb.previousElementSibling&&cb.previousElementSibling.tagName==='INPUT'?cb.previousElementSibling:null)||document.getElementById(cb.htmlFor||'-');" & _
            "if(box&&box.type==='checkbox'&&!box.checked&&!window.__crownHist){window.__crownHist=1;box.click();return 'wait';}}" & _
            "var tb=[].slice.call(document.querySelectorAll('table')).filter(function(x){var h=(x.innerText||'');return /T-Eff/.test(h)&&/T-Exp/.test(h);});" & _
            "if(!tb.length)return '';var rows=tb[tb.length-1].querySelectorAll('tr'),hi=-1,ei=-1,xi=-1,out=[];" & _
            "for(var i=0;i<rows.length;i++){var c=[].map.call(rows[i].cells,function(z){return (z.innerText||'').replace(/\s+/g,' ').trim();});" & _
            "if(hi<0){var a=c.indexOf('Type'),b=c.indexOf('T-Eff'),d=c.indexOf('T-Exp');if(b>=0&&d>=0){hi=a;ei=b;xi=d;}continue;}" & _
            "if(c.length>Math.max(ei,xi))out.push((hi>=0?c[hi]:'')+'|'+c[ei]+'|'+c[xi]);}" & _
            "return out.length?out.join('~'):'';"))
        On Error GoTo 0
        If Len(r) > 0 And r <> "wait" Then Exit Do
    Loop While (Now - started) * 86400 < 20

    If Len(r) = 0 Or r = "wait" Then Exit Function

    rows = Split(r, "~")

    For i = 0 To UBound(rows)
        f = Split(rows(i) & "||", "|")
        eff = CrownUsDate(Split(Trim$(f(1)) & " ", " ")(0))
        exp = CrownUsDate(Split(Trim$(f(2)) & " ", " ")(0))

        ' A term that starts on/after the website's term ended and ends by the
        ' time the current one starts - each once, oldest first as Verve lists them.
        If eff > 0 And exp > 0 And eff >= siteEnds - 7 And exp <= curEff + 7 And eff < curEff - 7 Then
            If InStr(seen, "|" & CStr(eff) & "|") = 0 Then
                seen = seen & "|" & CStr(eff) & "|"
                said = said & IIf(Len(said) > 0, "; ", "") & policyNo & " " & Format$(CDate(eff), "mm/dd/yyyy") & _
                       " - " & Format$(CDate(exp), "mm/dd/yyyy")
            End If
        End If
    Next i

    CrownVerveTermsBetween = said
End Function


' The newest term on Verve's Policy History tab, as "effective|expiration"
' ("" when the tab cannot be read). Same table CrownVerveTermsBetween reads.
Private Function CrownVerveLatestTerm(ByVal drv As ChromeDriver) As String
    Dim r As String, rows() As String, f() As String, i As Long, started As Date
    Dim best As Double, exp As Double

    On Error Resume Next
    r = CStr(drv.ExecuteScript( _
        "var t=[].slice.call(document.querySelectorAll('a,span,li,div,td')).filter(function(x){" & _
        "return x.getClientRects().length&&(x.innerText||'').trim()==='Policy History'&&" & _
        "![].some.call(x.children,function(k){return (k.innerText||'').trim()==='Policy History';});});" & _
        "if(!t.length)return 'none';t[0].click();return 'ok';"))
    On Error GoTo 0
    If r <> "ok" Then Exit Function

    started = Now
    Do
        drv.Wait 800
        DoEvents
        On Error Resume Next
        r = CStr(drv.ExecuteScript( _
            "var tb=[].slice.call(document.querySelectorAll('table')).filter(function(x){var h=(x.innerText||'');return /T-Eff/.test(h)&&/T-Exp/.test(h);});" & _
            "if(!tb.length)return '';var rows=tb[tb.length-1].querySelectorAll('tr'),ei=-1,xi=-1,out=[];" & _
            "for(var i=0;i<rows.length;i++){var c=[].map.call(rows[i].cells,function(z){return (z.innerText||'').replace(/\s+/g,' ').trim();});" & _
            "if(ei<0){var b=c.indexOf('T-Eff'),d=c.indexOf('T-Exp');if(b>=0&&d>=0){ei=b;xi=d;}continue;}" & _
            "if(c.length>Math.max(ei,xi))out.push(c[ei]+'|'+c[xi]);}" & _
            "return out.join('~');"))
        On Error GoTo 0
        If Len(r) > 0 Then Exit Do
    Loop While (Now - started) * 86400 < 15

    If Len(r) = 0 Then Exit Function

    rows = Split(r, "~")

    For i = 0 To UBound(rows)
        f = Split(rows(i) & "|", "|")
        exp = CrownUsDate(Split(Trim$(f(1)) & " ", " ")(0))

        If exp > best Then
            best = exp
            CrownVerveLatestTerm = Split(Trim$(f(0)) & " ", " ")(0) & "|" & Split(Trim$(f(1)) & " ", " ")(0)
        End If
    Next i
End Function


' Verve's own Policy Status line as a word for the website: "Policy is
' Currently In-Force" = Active; cancelled / expired / non-renewed / lapsed
' as such; anything else "" (not guessed).
Private Function CrownVerveStatusWord(ByVal said As String) As String
    said = LCase$(said)
    If Len(said) = 0 Then Exit Function

    If InStr(said, "in-force") > 0 Or InStr(said, "in force") > 0 Or InStr(said, "inforce") > 0 Then
        CrownVerveStatusWord = "Active"
    ElseIf InStr(said, "pending cancel") > 0 Then
        CrownVerveStatusWord = "Pending Cancellation"
    ElseIf InStr(said, "cancel") > 0 Then
        CrownVerveStatusWord = "Cancelled"
    ElseIf InStr(said, "expire") > 0 Or InStr(said, "non-renew") > 0 Or InStr(said, "nonrenew") > 0 Or InStr(said, "lapse") > 0 Then
        CrownVerveStatusWord = "Expired"
    End If
End Function


' The term on Verve's Policy Info tab (the tab a policy opens on):
' "Effective|Expiration|Policy Status" as Verve writes them, e.g.
' "07/15/2026|01/15/2027|Policy is Currently In-Force".
Private Function CrownVerveTermDates(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVerveTermDates = CStr(drv.ExecuteScript( _
        "var o={};[].slice.call(document.querySelectorAll('td,th')).forEach(function(c){" & _
        "var t=(c.innerText||'').replace(/\s+/g,' ').trim();" & _
        "if((t==='Effective'||t==='Expiration')&&!o[t]&&c.nextElementSibling&&c.getClientRects().length)" & _
        "o[t]=(c.nextElementSibling.innerText||'').trim();});" & _
        "var b=(document.body&&document.body.innerText||'').replace(/\s+/g,' ');" & _
        "var m=/(Policy is (?:Currently )?[A-Za-z\- ]{3,40}?)(?= Policy Messages| Insured Info|$|\.)/i.exec(b);" & _
        "var cx=/Policy Cancell?ed Effective:?\s*(\d{1,2}\/\d{1,2}\/\d{4})/i.exec(b);" & _
        "return (o.Effective||'')+'|'+(o.Expiration||'')+'|'+(m?m[1].trim():'')+'|'+(cx?cx[1]:'');"))
    On Error GoTo 0
End Function


Private Sub CrownVerveRemember(ByVal policyNo As String, ByVal why As String)
    Dim ws As Worksheet, r As Long, last As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("VerveFinished")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "VerveFinished"
        ws.Range("A1:C1").Value = Array("Policy number", "Why it is passed over", "Seen on")
        ws.Columns(1).NumberFormat = "@"
        ws.Columns(2).ColumnWidth = 80
    End If

    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For r = 2 To last
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), Trim$(policyNo), vbTextCompare) = 0 Then Exit For
    Next r

    If r > last Then r = last + 1
    If r < 2 Then r = 2

    ws.Cells(r, 1).Value = Trim$(policyNo)
    ws.Cells(r, 2).Value = why
    ws.Cells(r, 3).Value = Date
End Sub


' A policy we can stop asking about.
'
'   "Policies that have been cancelled for 60 days do not have to be
'    accounted for. maybe it could mean less work."
'
' Only where the website can prove it: a status that says cancelled AND a
' cancel date more than sixty days behind us. A cancellation with no date
' on it is still looked up, because nothing here knows how old it is - and
' a policy skipped wrongly is one nobody ever looks at again.
Private Function CrownLongCancelled(ByRef parts As Variant, ByRef since As String) As Boolean
    Dim words As String
    Dim cancelledOn As Double

    since = ""

    If UBound(parts) < 10 Then Exit Function

    words = CStr(parts(6)) & " " & CStr(parts(7))

    If InStr(1, words, "cancel", vbTextCompare) = 0 _
       And InStr(1, words, "laps", vbTextCompare) = 0 _
       And InStr(1, words, "cx", vbTextCompare) = 0 Then
        Exit Function
    End If

    cancelledOn = CrownUsDate(CStr(parts(10)))

    If cancelledOn = 0 Then Exit Function
    If cancelledOn > CDbl(Date) - CANCELLED_LONG_ENOUGH Then Exit Function

    since = Trim$(CStr(parts(10)))
    CrownLongCancelled = True
End Function

' The end of the policy period on the website (column 14 of the policy list,
' 4 Nov) when it is before today, as text; "" otherwise or when not given.
Public Function CrownPeriodEnded(ByRef parts As Variant) As String
    Dim ends As Double

    If UBound(parts) < 14 Then Exit Function

    ends = CrownUsDate(CStr(parts(14)))
    If ends = 0 Or ends >= CDbl(Date) Then Exit Function

    CrownPeriodEnded = Trim$(CStr(parts(14)))
End Function

' Writes Expired on an old term and says so on the payments sheet. True when the website took it.
Private Function CrownWriteExpired(ByVal ws As Worksheet, ByVal row As Long, ByVal recordId As String, _
                                   ByVal endedOn As String, ByVal siteSaid As String, ByVal why As String) As Boolean
    Dim answer As String

    answer = CrownApiUpdate(CROWN_FORM_POLICY, CLng(recordId), _
                            Array("Status_", "Last_Updated"), _
                            Array("Expired", Format$(Now, "mm-dd-yyyy hh:mm AM/PM")))
    ws.Cells(row, 6).value = "Expired"
    ws.Cells(row, 7).value = Now

    If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
        ws.Cells(row, 8).value = "written Expired - policy period ended " & endedOn & ", the website said " & siteSaid & ", and " & why
        CrownWriteExpired = True
    Else
        ws.Cells(row, 8).value = "Expired NOT written (" & IIf(Len(answer) = 0, "website did not answer", answer) & ") - " & why
    End If
End Function

' The status the website shows: the Status box, or Policy Status when that is empty.
Public Function CrownSiteStatus(ByRef parts As Variant) As String
    If UBound(parts) < 7 Then Exit Function

    CrownSiteStatus = Trim$(CStr(parts(7)))
    If Len(CrownSiteStatus) = 0 Or LCase$(CrownSiteStatus) = "n/a" Then CrownSiteStatus = Trim$(CStr(parts(6)))
End Function

' Active, In-Force, Reinstatement, New Business, Renewal... - a word that says
' the policy is running. Not when it also says cancelled, lapsed or expired.
Public Function CrownActiveWord(ByVal status As String) As Boolean
    Dim s As String

    s = LCase$(status)
    If InStr(s, "cancel") > 0 Or InStr(s, "laps") > 0 Or InStr(s, "expire") > 0 Or InStr(s, "rescind") > 0 Then Exit Function

    CrownActiveWord = InStr(s, "active") > 0 Or InStr(s, "force") > 0 Or InStr(s, "reinstat") > 0 _
                      Or InStr(s, "new business") > 0 Or InStr(s, "renew") > 0
End Function


' The "Verify Phone number" dialog, out of the way.
'
' United puts it over the policy page. Everything underneath it is still
' in the page, so nothing errors - the figures simply come back as they
' were on the last policy, or as nothing at all.
'
' It only ever clicks the choice that says "Do not", never the other one.
' If that wording is not there it closes the dialog instead and says so.
' Nothing here is ever going to change a customer's telephone number
' because a radio button moved.
Private Function CrownDismissPhoneCheck(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "var rs=document.querySelectorAll('input[type=radio]'),pick=null;" & _
        "function labelOf(r){var t='';" & _
        "if(r.id){var l=document.querySelector('label[for=\""'+r.id+'\""]');if(l)t+=' '+(l.innerText||'');}" & _
        "var n=r.nextSibling,hops=0;" & _
        "while(n&&hops<6){if(n.nodeType===1&&n.tagName==='INPUT')break;" & _
        "t+=' '+(n.textContent||'');n=n.nextSibling;hops++;}return t;}" & _
        "for(var i=0;i<rs.length;i++){" & _
        "if(/do\s*not\s*change\s*phone/i.test(labelOf(rs[i]))){pick=rs[i];break;}}" & _
        "if(pick){pick.click();" & _
        "var f=pick.form||document," & _
        "bs=f.querySelectorAll('input[type=submit],input[type=button],button');" & _
        "for(var b=0;b<bs.length;b++){" & _
        "var v=((bs[b].value||bs[b].innerText||'')+'').replace(/^\s+|\s+$/g,'').toLowerCase();" & _
        "if(v==='submit'){bs[b].click();return 'phone check answered';}}" & _
        "return 'phone check answered, no Submit found';}" & _
        "if((document.body.innerText||'').indexOf('Verify Phone number')<0)return '';" & _
        "var xs=document.querySelectorAll('a,span,button,img,div');" & _
        "for(var x=0;x<xs.length;x++){var w=((xs[x].innerText||xs[x].title||'')+'')" & _
        ".replace(/^\s+|\s+$/g,'');" & _
        "if(w==='×'||w==='x'||w.toLowerCase()==='close'){xs[x].click();" & _
        "return 'phone check closed';}}" & _
        "return 'phone check in the way and would not close';")
    On Error GoTo 0

    CrownDismissPhoneCheck = answer
End Function

' The address of one policy on United, so it can be opened without going
' anywhere near the search box.
'
' A dialog left open on the last page can stop a click landing. It cannot
' stop a navigation - the page is replaced either way - and that is what
' keeps one stuck screen from being read as a hundred policies.
'
' The host is taken from wherever the browser already is rather than
' written in, because the agent site is per state.
Private Function CrownUaigPolicyUrl(ByVal drv As ChromeDriver, ByVal policyNo As String) As String
    Dim here As String, host As String
    Dim letters As String, digits As String
    Dim i As Long, at As Long
    Dim ch As String

    digits = CrownDigits(policyNo)
    If Len(digits) = 0 Then Exit Function

    For i = 1 To Len(policyNo)
        ch = UCase$(Mid$(policyNo, i, 1))

        If ch >= "A" And ch <= "Z" Then
            letters = letters & ch
        ElseIf ch >= "0" And ch <= "9" Then
            Exit For
        End If
    Next i

    On Error Resume Next
    here = CStr(drv.Url)
    On Error GoTo 0

    If Len(here) < 12 Then Exit Function

    at = InStr(9, here, "/")
    If at = 0 Then Exit Function

    host = Left$(here, at - 1)

    CrownUaigPolicyUrl = host & "/agents/ndmacro/cmn_Review.mac/ValidatePolicy" & _
                         "?dbxPolcyPfx=" & letters & "&tbxPolicyNo=" & digits & _
                         "&TRANSFLG=PE&strPolcntFlag=Y&strMtermFlag=Y"
End Function

' What the policy page says about itself.
'
' It carries "Previous Policy Number" and "Rewritten Policy Number" -
' United naming the term before this one and the term that replaced it -
' along with the number, dates and status of the one being looked at. All
' of that beats anything worked out from a list.
'
' Comes back as six parts separated by | :
'   number | previous | rewritten | effective | expiration | status
Private Function CrownUaigDetail(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function tidy(s){return (s||'').replace(/\s+/g,' ').replace(/^ | $/g,'');}" & _
        "var cells=document.getElementsByTagName('td');" & _
        "function val(label){for(var i=0;i<cells.length;i++){" & _
        "if(tidy(cells[i].innerText)!==label)continue;" & _
        "for(var j=i+1;j<Math.min(i+3,cells.length);j++){" & _
        "var v=tidy(cells[j].innerText);if(v)return v.replace(/[|]/g,' ');}" & _
        "return '';}return '';}" & _
        "return [val('Policy Number'),val('Previous Policy Number')," & _
        "val('Rewritten Policy Number'),val('Policy Effective')," & _
        "val('Policy Expiration'),val('Policy Status')].join('|');")
    On Error GoTo 0

    CrownUaigDetail = answer
End Function

' ---------------------------------------------------------------------
' Renewals United filed under a NEW number (Tony, 26 Oct). Jasmine
' Hodges: GAI 204580 expired, the renewal is GAI-10204580 - the old
' number with 10 in front - and searching the old number never shows it.
' Its page names the old one as "Previous Policy Number", so that is the
' proof it is this customer's renewal and not somebody else's policy.
' ---------------------------------------------------------------------

' The money on a United policy page, as four parts separated by | :
'   first payment | instalment | payment day | total premium
' First payment = the payment already posted (E-CHECK -238.00 -> 238.00).
' Instalment and day come from the first instalment line, once United has
' one ("n/a until it is there"). Anything not shown comes back empty.
Private Function CrownUaigBilling(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function t(s){return (s||'').replace(/\s+/g,' ').trim();}" & _
        "function money(s){var m=t(s).replace(/,/g,'').match(/-?\s*\$?\s*-?\s*(\d+(?:\.\d{1,2})?)/);return m?m[1]:'';}" & _
        "var body=t(document.body.innerText);" & _
        "var tot=(body.match(/Total Premium\s*\$?\s*([\d,]+\.\d{2})/i)||[])[1]||'';" & _
        "var first='',inst='',day='';" & _
        "var tables=document.querySelectorAll('table');" & _
        "for(var k=0;k<tables.length;k++){var rows=tables[k].rows;if(!rows||rows.length<2)continue;" & _
        "var head=-1,ia=-1,idue=-1;" & _
        "for(var r=0;r<rows.length&&head<0;r++){var c=rows[r].cells;for(var j=0;j<c.length;j++){var x=t(c[j].innerText).toLowerCase();" & _
        "if(x==='amount')ia=j;if(x==='due')idue=j;}if(ia>=0&&idue>=0)head=r;else{ia=-1;idue=-1;}}" & _
        "if(head<0)continue;" & _
        "for(var r2=head+1;r2<rows.length;r2++){var c2=rows[r2].cells;if(c2.length<=ia)continue;" & _
        "var name=t(c2[0].innerText),amt=t(c2[ia].innerText);" & _
        "if(!first&&/-/.test(amt)&&!/business|installment|fee/i.test(name))first=money(amt);" & _
        "if(!inst&&/install/i.test(name)){inst=money(amt);var d=t(c2[idue].innerText).match(/^(\d{1,2})[-\/](\d{1,2})/);if(d)day=String(+d[2]);}}" & _
        "if(first||inst)break;}" & _
        "return [first,inst,day,tot.replace(/,/g,'')].join('|');"))
    If Err.Number <> 0 Then answer = ""
    Err.Clear
    On Error GoTo 0

    CrownUaigBilling = answer
End Function

' "Your payments are due on the 15th of each month" - the wording of the
' policy form's Payment day list (the website matches the spacing).
Private Function CrownPayDayText(ByVal dayNumber As String) As String
    Dim n As Long, suffix As String

    n = Val(dayNumber)
    If n < 1 Or n > 31 Then Exit Function

    Select Case n
    Case 1, 21, 31: suffix = "st"
    Case 2, 22: suffix = "nd"
    Case 3, 23: suffix = "rd"
    Case Else: suffix = "th"
    End Select

    CrownPayDayText = "Your payments are due on the " & n & suffix & " of each month"
End Function

' An expired policy: is there a renewal under "10" & its number? Added to
' renewals (to be offered at the end of the run) only when the page names
' this policy as its Previous Policy Number. Says what it found either way.
Private Sub CrownUaigFindRenewal(ByVal drv As ChromeDriver, ByVal ws As Object, ByVal row As Long, _
                                 ByVal recordId As String, ByVal siteNumber As String, _
                                 ByVal policyDigits As String, ByVal index As Object, _
                                 ByVal names As Object, ByVal renewals As Collection)
    Dim By As New Selenium.By
    Dim candidate As String, url As String, detail As String, billing As String
    Dim dueAmt As String, said As String, core As String

    ' 12 Nov (Tony, Leonard Austin): the website held "GAI 000201511" - the
    ' same 201511 with zeros in front - so this never looked for 10201511.
    core = CrownNoLeadingZeros(policyDigits)
    If Len(core) <> 6 Then Exit Sub    ' the only pattern United has shown so far

    candidate = "10" & core

    If index.Exists(candidate) Then
        ws.Cells(row, 11).value = ws.Cells(row, 11).value & " Renewal " & candidate & _
                                  " is already on the site as record " & index(candidate) & "."
        Exit Sub
    End If

    On Error Resume Next
    url = CrownUaigPolicyUrl(drv, Replace(siteNumber, policyDigits, candidate))
    If Len(url) = 0 Then Exit Sub

    drv.Get url
    drv.Wait 1500
    CrownDismissPhoneCheck drv

    If Not CrownUaigOnPolicy(drv) Then
        said = " No renewal under " & candidate & "."
    Else
        detail = CrownUaigDetail(drv)

        If CrownDigits(CrownPart(detail, 0)) <> candidate Then
            said = " No renewal under " & candidate & "."
        ElseIf CrownNoLeadingZeros(CrownDigits(CrownPart(detail, 1))) <> core Then
            said = " " & CrownPart(detail, 0) & " exists but is not this policy's renewal (previous number " & _
                   CrownPart(detail, 1) & ") - left alone."
        Else
            billing = CrownUaigBilling(drv)
            If drv.IsElementPresent(By.ID("CURAMTDUE")) Then dueAmt = drv.FindElementById("CURAMTDUE").value

            renewals.Add Array(recordId, CrownPart(detail, 0), CrownPart(detail, 3), CrownPart(detail, 4), _
                               dueAmt, "", "", CrownPart(detail, 5), names(policyDigits), siteNumber, _
                               CrownPart(billing, 0), CrownPart(billing, 1), CrownPart(billing, 2), CrownPart(billing, 3))
            index.Add candidate, recordId
            said = " RENEWED as " & CrownPart(detail, 0) & " (its Previous Policy Number is this policy)" & _
                   IIf(Len(CrownPart(billing, 0)) > 0, ", first payment " & CrownPart(billing, 0), "") & _
                   IIf(Len(CrownPart(billing, 1)) > 0, ", instalment " & CrownPart(billing, 1), ", instalment not set yet") & "."
        End If
    End If

    ws.Cells(row, 11).value = ws.Cells(row, 11).value & said
    Err.Clear
    On Error GoTo 0
End Sub


' "000201511" -> "201511".
Private Function CrownNoLeadingZeros(ByVal digits As String) As String
    Dim i As Long

    For i = 1 To Len(digits)
        If Mid$(digits, i, 1) <> "0" Then Exit For
    Next i

    CrownNoLeadingZeros = Mid$(digits, i)
End Function

' One of those six, or nothing.
Private Function CrownPart(ByVal packed As String, ByVal which As Long) As String
    Dim parts() As String

    If Len(packed) = 0 Then Exit Function

    parts = Split(packed, "|")

    If which <= UBound(parts) Then CrownPart = Trim$(parts(which))
End Function


Public Sub CrownUaigPaymentDue()
    Dim drv As ChromeDriver, clsDrv As Chrm
    Dim By As New Selenium.By
    Dim Keys As New Selenium.Keys
    Dim wsInput As Worksheet, ws As Worksheet
    Dim policies As Collection, parts As Variant
    Dim index As Object, names As Object
    Dim renewals As Collection
    Dim policyDigits As String, recordId As String, siteNumber As String
    Dim liveNumber As String, liveDigits As String
    Dim termEff As String, termExp As String, listStatus As String
    Dim dueAmount As String, dueDate As String, cancelDate As String
    Dim policyStatus As String, detailStatus As String
    Dim listText As String, note As String, answer As String, jsScript As String
    Dim detail As String, phoneNote As String
    Dim pageDigits As String, chosenDigits As String
    Dim policyUrl As String
    Dim openedByUrl As Boolean
    Dim wrongPage As Boolean
    Dim lost As Long
    Dim row As Long, done As Long, blank As Long, pick As Long, madeCount As Long
    Dim skipped As Long
    Dim cancelledOn As String
    Dim billing As String
    Dim i As Long

    Set wsInput = ThisWorkbook.Worksheets("Input")

    ' Our United Auto policies, newest first. If the website has none, or
    ' cannot be reached, stop here rather than open a browser for nothing.
    Set policies = CrownPolicyRows("United Auto")

    If policies.Count = 0 Then
        CrownPayBox "No United Auto policies came back from the website.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    ' The digits of every policy number we hold, so a number United gives
    ' back can be recognised as one we already have.
    Set index = CreateObject("Scripting.Dictionary")
    Set names = CreateObject("Scripting.Dictionary")

    For Each parts In policies
        policyDigits = CrownDigits(parts(2))

        If Len(policyDigits) > 0 And Not index.Exists(policyDigits) Then
            index.Add policyDigits, parts(0)
            names.Add policyDigits, Trim$(parts(4) & " " & parts(5))
        End If
    Next parts

    Set renewals = New Collection

    Set ws = CrownSheet("CrownPayments")
    ws.Cells.ClearContents
    ws.Columns(2).NumberFormat = "@"       ' a long policy number is not a sum
    ws.Columns(3).NumberFormat = "@"
    ws.Range("A1:K1").value = Array("Record number", "Policy on our site", "Policy at United", _
                                    "Amount due", "Due date", "Cancel date", "Policy status", _
                                    "Term effective", "Term expires", "When", "What happened")
    row = 2

    Set clsDrv = New Chrm
    Set clsDrv.ChrmDriver = New ChromeDriver
    Set drv = clsDrv.ChrmDriver

    On Error Resume Next
    drv.AddArgument "--force-device-scale-factor=0.70"
    drv.Start
    On Error GoTo 0

    ' Chrome did not start (usually: Chrome updated, chromedriver is old) - say so in words.
    If Not CrownChromeOk(drv) Then Exit Sub

    drv.Get wsInput.Range("URL_26").value
    EnterData drv, Keys, "tbxUserID", wsInput.Range("USER_26").value, "ID", "", True
    EnterData drv, Keys, "tbxPassword", wsInput.Range("PASS_26").value, "ID", "", True
    drv.Keyboard.SendKeys Keys.Enter

    LoopElementUntilFoundBYXPATH drv, "//a[normalize-space(text())='Quote']"
    LoopElementUntilFound drv, "rpthref"

    ' Straight to Policy Inquiry. No reports, no downloads, no tabs - the
    ' list of what to look up came from us, so nothing here depends on
    ' which report United happens to show first.
    ClickElement drv, "//a[normalize-space(text())='Work with Policies']", "XPATH"
    ClickElement drv, "//a[normalize-space(text())='Policy Inquiry']", "XPATH"

    For i = 1 To policies.Count
        parts = policies(i)
        recordId = parts(0)
        siteNumber = parts(2)
        policyDigits = CrownDigits(siteNumber)

        If Len(policyDigits) = 0 Then GoTo NextPolicy

        ' Cancelled long enough ago that nothing about it can change.
        If CrownLongCancelled(parts, cancelledOn) Then
            ws.Cells(row, 1).value = recordId
            ws.Cells(row, 2).value = siteNumber
            ws.Cells(row, 11).value = "skipped - cancelled since " & cancelledOn
            skipped = skipped + 1
            row = row + 1
            GoTo NextPolicy
        End If

        dueAmount = ""
        dueDate = ""
        cancelDate = ""
        policyStatus = ""
        detailStatus = ""
        liveNumber = ""
        termEff = ""
        termExp = ""
        listStatus = ""
        note = ""
        phoneNote = ""
        chosenDigits = ""

        On Error Resume Next

        ' Straight to the policy's own address first. Nothing on the last
        ' page can get in the way of a navigation.
        openedByUrl = False
        policyUrl = CrownUaigPolicyUrl(drv, siteNumber)

        If Len(policyUrl) > 0 Then
            drv.Get policyUrl
            drv.Wait 1500
            phoneNote = CrownDismissPhoneCheck(drv)

            If CrownUaigOnPolicy(drv) Then openedByUrl = True
        End If

        ' The search box is the fallback, and still the way a renewed policy
        ' is found - it is the search that answers with the list of terms.
        If openedByUrl Then
            lost = 0
            GoTo ReadThePolicy
        End If

        ' Bounded, and the answer is acted on. LoopElementUntilFound gives
        ' up quietly after fifty tries, and everything that followed was
        ' inside an On Error - so a search box that never came back looked
        ' exactly like a search that worked.
        If Not CrownWaitFor(drv, By, "ID", "tbxPolicyNo", 20) Then
            lost = lost + 1
            ws.Cells(row, 1).value = recordId
            ws.Cells(row, 2).value = siteNumber
            ws.Cells(row, 11).value = "the policy search box never came back - nothing written"
            blank = blank + 1
            row = row + 1

            ' Three in a row means we are stuck on something, and another
            ' hundred of these would just be the same screen read again.
            If lost >= 3 Then
                CrownPayBox "United stopped answering after " & (i - 1) & " policies." & vbCrLf & vbCrLf & _
                       "Nothing has been written from the screen it is stuck on. " & _
                       "Close the browser, look at what is on it, and run this again.", _
                       vbExclamation, "Crown Superior"
                Exit For
            End If

            GoTo NextPolicy
        End If

        lost = 0
        drv.FindElementById("tbxPolicyNo").Clear
        drv.FindElementById("tbxPolicyNo").SendKeys policyDigits
        ClickElement drv, "btnSubmitPol1", "ID"
        drv.Wait 2000

        ' Anything United has put over the page, out of the way first.
        ' Held separately: the list summary is written into note below, and
        ' would otherwise throw this away.
        phoneNote = CrownDismissPhoneCheck(drv)

        ' A renewed policy answers with its terms instead of going
        ' straight to one of them.
        '
        ' Asked in this order on purpose: only look for a list when we are
        ' not already on a policy. A policy page that happened to carry the
        ' words "Term Effective Date" anywhere on it would otherwise be
        ' read as a list, and clicked, for all hundred and thirty-nine of
        ' them rather than the four that need it.
        listText = ""

        If Not CrownUaigOnPolicy(drv) Then
            listText = drv.ExecuteScript(CrownUaigListScript())

            If Len(listText) > 0 Then
                pick = CrownUaigPickRow(listText, liveNumber, termEff, termExp, listStatus, note)

                If pick > 0 Then
                    chosenDigits = CrownDigits(liveNumber)
                    drv.ExecuteScript CrownUaigClickScript(pick)
                    drv.Wait 2500
                End If
            End If
        End If

        ' Only read a policy if we are actually looking at one. Reading
        ' the list as though it were a policy is how empty answers get
        ' written over good ones.
ReadThePolicy:
        wrongPage = False

        If CrownUaigOnPolicy(drv) Then
            phoneNote = Trim$(phoneNote & " " & CrownDismissPhoneCheck(drv))

            ' What the page says about itself beats anything the list said.
            detail = CrownUaigDetail(drv)
            pageDigits = CrownDigits(CrownPart(detail, 0))

            ' And the page has to BE the policy we went looking for.
            '
            ' A renewed policy legitimately opens under its other number, so
            ' the term picked out of the list counts as a match too. Anything
            ' else is another customer's screen, and nothing on it belongs on
            ' this record.
            If Len(pageDigits) = 0 Then
                wrongPage = True
                note = Trim$(note & " the page did not say which policy it was - nothing written")
            ElseIf CrownNoLeadingZeros(pageDigits) <> CrownNoLeadingZeros(policyDigits) _
                   And CrownNoLeadingZeros(pageDigits) <> CrownNoLeadingZeros(chosenDigits) Then
                wrongPage = True
                note = Trim$(note & " United was still showing " & CrownPart(detail, 0) & _
                             " - nothing written")
            End If

            If Len(CrownPart(detail, 0)) > 0 Then liveNumber = CrownPart(detail, 0)
            If Len(CrownPart(detail, 3)) > 0 Then termEff = CrownPart(detail, 3)
            If Len(CrownPart(detail, 4)) > 0 Then termExp = CrownPart(detail, 4)

            ' United saying, in as many words, that this term was replaced.
            If Len(CrownPart(detail, 2)) > 0 Then
                note = Trim$(note & " rewritten as " & CrownPart(detail, 2) & ".")
            End If

            If drv.IsElementPresent(By.ID("CURAMTDUE")) Then
                dueAmount = drv.FindElementById("CURAMTDUE").value
            End If

            detailStatus = drv.FindElementByXPath( _
                "//td[.//font[contains(.,'Policy Status')]]/following-sibling::td//strong").text

            If Trim$(detailStatus) = "" Then
                detailStatus = drv.FindElementByXPath( _
                    "//font[contains(text(),'Policy Status')]/ancestor::td/following-sibling::td//font").text
            End If

            detailStatus = Replace(detailStatus, vbLf, " ")
            detailStatus = Application.WorksheetFunction.Trim(detailStatus)

            ' The last starred instalment line is the one that is due.
            jsScript = "var rows = document.evaluate(" & _
                       """" & "//tr[td//font[contains(.,'Installment') and contains(.,'*')]]" & """" & _
                       ", document, null, XPathResult.ORDERED_NODE_SNAPSHOT_TYPE, null);" & _
                       "if (rows.snapshotLength > 0) {" & _
                       "  var lastRow = rows.snapshotItem(rows.snapshotLength - 1);" & _
                       "  var cells = lastRow.getElementsByTagName('td');" & _
                       "  if (cells.length >= 7) { return cells[6].innerText.trim(); }" & _
                       "} return '';"
            dueDate = drv.ExecuteScript(jsScript)

            ' The date United puts beside the words "Cancellation Date" -
            ' never just the first date in the schedule box. On an active
            ' policy that first date is the PAYMENT due date, which is how
            ' the run of 16 Oct wrote 10-05 as the cancel date of a policy
            ' United cancels on 10/20 (26 active policies the same way).
            ' No such words on the page = no cancellation = left empty.
            cancelDate = drv.ExecuteScript( _
                "var d=/(\d{1,2}\/\d{1,2}\/\d{2,4})/;" & _
                "var re=/cancel\w*\s*(?:eff\w*\s*)?date\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i;" & _
                "var box=document.querySelector('#spnShowSchedule');" & _
                "var m=re.exec(((box&&box.innerText)||'').replace(/\u00a0/g,' '));" & _
                "if(!m)m=re.exec((document.body.innerText||'').replace(/\u00a0/g,' '));" & _
                "if(m)return m[1];" & _
                "var ps=document.querySelectorAll('#spnShowSchedule span.pay-dt');" & _
                "for(var i=0;i<ps.length;i++){var row=ps[i].closest('tr')||ps[i].parentNode;" & _
                "var t=(row.innerText||'').replace(ps[i].innerText,'');" & _
                "if(/cancel/i.test(t)){var x=d.exec(ps[i].innerText);if(x)return x[1];}}" & _
                "return '';")
            cancelDate = Trim$(CStr(cancelDate))

            ' A policy already lapsed or cancelled: the one date in the box
            ' is its cancel date (what the runs have always read there).
            If Len(cancelDate) = 0 And (InStr(1, detailStatus, "lapse", vbTextCompare) > 0 _
                                        Or InStr(1, detailStatus, "cancel", vbTextCompare) > 0) Then
                cancelDate = Trim$(CStr(drv.ExecuteScript( _
                    "var c = document.querySelector('#spnShowSchedule span.pay-dt');" & _
                    "return c ? c.innerText.trim() : '';")))
            End If
        ElseIf Len(listText) > 0 Then
            If Len(note) = 0 Then note = "United listed its terms but would not open one"
        End If

        On Error GoTo 0

        If wrongPage Then
            dueAmount = ""
            dueDate = ""
            cancelDate = ""
            detailStatus = ""
            listStatus = ""
            liveNumber = ""
            termEff = ""
            termExp = ""
        End If

        note = Trim$(note & " " & phoneNote)

        ' The list's own wording, unless the policy page gave a better one.
        policyStatus = detailStatus
        If Len(Trim$(policyStatus)) = 0 Then policyStatus = listStatus

        If Len(liveNumber) = 0 Then liveNumber = siteNumber
        liveDigits = CrownDigits(liveNumber)

        ws.Cells(row, 1).value = recordId
        ws.Cells(row, 2).value = siteNumber
        ws.Cells(row, 3).value = liveNumber
        ws.Cells(row, 4).value = dueAmount
        ws.Cells(row, 5).value = dueDate
        ws.Cells(row, 6).value = cancelDate
        ws.Cells(row, 7).value = policyStatus
        ws.Cells(row, 8).value = termEff
        ws.Cells(row, 9).value = termExp
        ws.Cells(row, 10).value = Now

        ' Nothing at all came back: the policy is not at this carrier, or
        ' the page did not load. Do not write emptiness over what the
        ' website already holds.
        If Len(Trim$(dueAmount)) = 0 And Len(Trim$(dueDate)) = 0 _
           And Len(Trim$(cancelDate)) = 0 And Len(Trim$(policyStatus)) = 0 Then
            ws.Cells(row, 11).value = Trim$("nothing found - left alone. " & note)
            blank = blank + 1
        Else
            answer = CrownApiUpdate(CROWN_FORM_POLICY, CLng(recordId), _
                Array("Web_pymnt_due", "updated_due_date", "updated_cancel_date", _
                      "Status_", "Update_due_dates", "Last_Updated", "Current_policy_no"), _
                Array(dueAmount, CrownDate(dueDate), CrownLiveCancel(policyStatus, CrownDate(cancelDate)), _
                      policyStatus, "Yes", Format$(Now, "mm-dd-yyyy hh:mm AM/PM"), liveNumber))

            If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
                ws.Cells(row, 11).value = Trim$("written. " & note)
                done = done + 1
            ElseIf Len(Trim$(answer)) = 0 Then
                ws.Cells(row, 11).value = "website did not answer - run again for this one"
            Else
                ws.Cells(row, 11).value = "refused: " & answer
            End If
        End If

        ' United has moved this policy on to a number we have never seen.
        ' ("GAI 000201511" on the website is United's 201511 - not a new number.)
        If Len(liveDigits) > 0 And CrownNoLeadingZeros(liveDigits) <> CrownNoLeadingZeros(policyDigits) Then
            If index.Exists(liveDigits) Then
                ws.Cells(row, 11).value = ws.Cells(row, 11).value & _
                    " The newer term is already on the site as record " & index(liveDigits) & "."
            Else
                renewals.Add Array(recordId, liveNumber, termEff, termExp, _
                                   dueAmount, dueDate, cancelDate, policyStatus, _
                                   names(policyDigits), siteNumber)
                index.Add liveDigits, recordId          ' so one run cannot offer it twice
                ws.Cells(row, 11).value = ws.Cells(row, 11).value & " RENEWED - new number."
            End If
        End If

        ' 27 Oct: the monthly payment and its day, on a record that still has
        ' none ("n/a until it is there then the run will catch it"). Read
        ' here, while this policy's own page is still on screen.
        If Not wrongPage And UBound(parts) >= 12 Then
            If Len(Trim$(CStr(parts(12)))) = 0 Or LCase$(Trim$(CStr(parts(12)))) = "n/a" Then
                billing = CrownUaigBilling(drv)

                If Len(CrownPart(billing, 1)) > 0 Then
                    answer = CrownApiUpdate(CROWN_FORM_POLICY, CLng(recordId), _
                        Array("Monthly", "Payment_day"), _
                        Array(CrownPart(billing, 1), IIf(Len(CrownPayDayText(CrownPart(billing, 2))) > 0, _
                              CrownPayDayText(CrownPart(billing, 2)), "n/a")))

                    If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
                        ws.Cells(row, 11).value = ws.Cells(row, 11).value & " Monthly set to " & CrownPart(billing, 1) & "."
                    End If
                End If
            End If
        End If

        ' 27 Oct: an expired policy whose renewal United filed under a new
        ' number that the search above never shows (Jasmine Hodges).
        If Not wrongPage And CrownNoLeadingZeros(liveDigits) = CrownNoLeadingZeros(policyDigits) _
           And InStr(1, policyStatus, "expire", vbTextCompare) > 0 Then
            CrownUaigFindRenewal drv, ws, row, recordId, siteNumber, policyDigits, index, names, renewals
        End If

        row = row + 1

NextPolicy:
        On Error Resume Next

        ' Clear the dialog BEFORE trying to navigate. It is modal - while it
        ' is up these two clicks do nothing, the search box never comes back,
        ' and the next policy gets read off this same screen. That is what
        ' put one policy's figures onto seventy records.
        CrownDismissPhoneCheck drv

        ClickElement drv, "//a[normalize-space(text())='Work with Policies']", "XPATH"
        ClickElement drv, "//a[normalize-space(text())='Policy Inquiry']", "XPATH"
        drv.Wait 800
        On Error GoTo 0
    Next i

    madeCount = CrownMakeRenewals(renewals, ws)

    ws.Activate

    CrownPayBox policies.Count & " United Auto policies on the website." & vbCrLf & _
           skipped & " cancelled more than " & CANCELLED_LONG_ENOUGH & " days ago and passed over." & vbCrLf & _
           done & " written back to the website." & vbCrLf & _
           blank & " had nothing to read and were left as they were." & vbCrLf & _
           renewals.Count & " had been renewed under a new number, " & madeCount & " added." & vbCrLf & vbCrLf & _
           "See the CrownPayments sheet for the detail. The Google Sheet " & _
           "picks the changes up within the hour.", vbInformation, "Crown Superior"
End Sub


' ---------------------------------------------------------------------
' 3. Renewals
' ---------------------------------------------------------------------
'
' Each one becomes a copy of the policy we already hold for that customer
' - same driver, same car, same cover - carrying the new number, the new
' term dates and "Renewal" as its description. The copy is made on the
' website, so nothing has to be typed back in.
'
' They are listed and agreed to first. A policy record is not something
' to create behind someone's back.
Public Function CrownMakeRenewals(ByVal renewals As Collection, ByVal ws As Object, _
                                  Optional ByVal carrier As String = "United", _
                                  Optional ByVal noteCol As Long = 11, _
                                  Optional ByVal adminNotes As Object = Nothing) As Long
    Dim renewal As Variant
    Dim fields As Variant, values As Variant
    Dim listing As String, answer As String, noteText As String
    Dim i As Long, made As Long

    If renewals.Count = 0 Then Exit Function

    For i = 1 To renewals.Count
        renewal = renewals(i)

        ' Verve renews under the same number (8 Nov) - then it is the term that is new.
        If StrComp(CStr(renewal(1)), CStr(renewal(9)), vbTextCompare) = 0 Then
            listing = listing & renewal(8) & " - " & renewal(9) & " renewed for " & renewal(2) & " to " & renewal(3)
        Else
            listing = listing & renewal(8) & " - " & renewal(9) & " is now " & renewal(1)
            If Len(renewal(2)) > 0 Then listing = listing & ", effective " & renewal(2)
        End If

        listing = listing & vbCrLf
    Next i

    ' 8 Nov (Tony: the tool "didnt recognize the new policy to create a new
    ' one for the renewal"): the 6 AM run adds them too - Yes when nobody is
    ' there to answer. Each one is listed on the PaymentLog.
    If CrownPayBox(renewals.Count & " of these policies have been renewed at " & carrier & _
              " and the new term is not on our website yet:" & vbCrLf & vbCrLf & listing & vbCrLf & _
              "Add each one as a new policy, copied from the one we hold, with the new " & _
              "number and dates and ""Renewal"" as the description?", _
              vbYesNo + vbQuestion, "Crown Superior", vbYes) <> vbYes Then
        Exit Function
    End If

    For i = 1 To renewals.Count
        renewal = renewals(i)

        ' "March 23, 2023" is how that form writes a policy date. Sent in
        ' any other shape it goes in as text the calendar cannot read.
        fields = Array("Policy number", "Current_policy_no", "Description", _
                       "today_date_amin", "exp_date_amin", _
                       "Web_pymnt_due", "updated_due_date", "updated_cancel_date", _
                       "Status_", "Update_due_dates", "Last_Updated")
        values = Array(renewal(1), renewal(1), "Renewal", _
                       CrownLongDate(renewal(2)), CrownLongDate(renewal(3)), _
                       renewal(4), CrownDate(renewal(5)), CrownDate(renewal(6)), _
                       renewal(7), "Yes", Format$(Now, "mm-dd-yyyy hh:mm AM/PM"))

        ' 27 Oct: the new term's own money, when United showed it - the first
        ' payment as down payment / amount to company / amount paid, the
        ' instalment as the monthly payment (n/a until United has one).
        If UBound(renewal) >= 13 Then
            If Len(CStr(renewal(10))) > 0 Then
                fields = CrownWith(fields, "Amount "): values = CrownWith(values, CStr(renewal(10)))
                fields = CrownWith(fields, "Amount to Co"): values = CrownWith(values, CStr(renewal(10)))
                fields = CrownWith(fields, "Amount Paid "): values = CrownWith(values, CStr(renewal(10)))
            End If

            fields = CrownWith(fields, "Monthly")
            values = CrownWith(values, IIf(Len(CStr(renewal(11))) > 0, CStr(renewal(11)), "n/a"))
            fields = CrownWith(fields, "Payment_day")
            values = CrownWith(values, IIf(Len(CrownPayDayText(CStr(renewal(12)))) > 0, CrownPayDayText(CStr(renewal(12))), "n/a"))
        End If

        ' 12 Nov (Tony, Assurance America): the terms in between, which are not
        ' added as records of their own, written into the new one's ADMIN NOTES.
        ' 16 Nov (Tony, Jazmine Hodges: renewed married with her spouse
        ' excluded, the copy said single): drivers and vehicles come from the
        ' old term, so the note says to check them.
        noteText = "Renewal made by the tool from record " & CStr(renewal(0)) & _
                   " - drivers, vehicles and marital status are copied from the previous term: check them against " & carrier & "."
        If Not adminNotes Is Nothing Then
            If adminNotes.Exists(CStr(renewal(0))) Then noteText = noteText & " " & CStr(adminNotes(CStr(renewal(0))))
        End If
        fields = CrownWith(fields, "ADMIN NOTES")
        values = CrownWith(values, noteText)

        answer = CrownClone(CROWN_FORM_POLICY, CLng(renewal(0)), fields, values)

        If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
            made = made + 1
            CrownNoteRenewal ws, CStr(renewal(0)), "renewal added as record " & CrownIdFrom(answer), noteCol
        ElseIf Len(Trim$(answer)) = 0 Then
            CrownNoteRenewal ws, CStr(renewal(0)), "renewal NOT added - the website did not answer", noteCol
        Else
            CrownNoteRenewal ws, CStr(renewal(0)), "renewal NOT added: " & answer, noteCol
        End If
    Next i

    CrownMakeRenewals = made
End Function

' The new record number out of the website's reply.
Private Function CrownIdFrom(ByVal answer As String) As String
    Dim at As Long, i As Long, ch As String

    at = InStr(1, answer, """id"":")
    If at = 0 Then Exit Function

    For i = at + 5 To Len(answer)
        ch = Mid$(answer, i, 1)
        If ch < "0" Or ch > "9" Then Exit For
        CrownIdFrom = CrownIdFrom & ch
    Next i
End Function

' Put a word about the renewal on the line the policy is already on.
Private Sub CrownNoteRenewal(ByVal ws As Object, ByVal recordId As String, ByVal words As String, _
                             Optional ByVal noteCol As Long = 11)
    Dim r As Long

    For r = 2 To 5000
        If Len(Trim$(CStr(ws.Cells(r, 1).value))) = 0 Then Exit For

        If CStr(ws.Cells(r, 1).value) = recordId Then
            ws.Cells(r, noteCol).value = ws.Cells(r, noteCol).value & " " & words
            Exit Sub
        End If
    Next r
End Sub

' The policy form keeps its effective and expiration dates written out -
' "March 23, 2023". Anything that is not a date is left exactly as it is
' rather than being turned into today by accident.
Public Function CrownLongDate(ByVal text As String) As String
    Dim when As Double

    text = Trim$(text)
    If Len(text) = 0 Then Exit Function

    when = CrownUsDate(text)

    If when = 0 Then
        CrownLongDate = text
    Else
        CrownLongDate = Format$(CDate(when), "mmmm d, yyyy")
    End If
End Function


' ---------------------------------------------------------------------
' 4. Trisura (Verve), one policy at a time
' ---------------------------------------------------------------------
'
' Same shape as the United one, and for the same reason: the list of what
' to look up comes from our website, so no report has to be downloaded,
' opened, trimmed and re-saved first. The sign-in and the page reading are
' his own, taken from ScrapeVervePaymentdue - the same boxes, the same
' labels, the same wait for the grey panel to go away.
'
' What Verve says about money lives on one line of text:
'
'   "Installment For $239.17 due on 9/29/2025"
'   "... Cancel Date: 10/12/2025"
'
' The first means a live schedule; the second means a cancellation is on
' the way, and the amount and date are then read from their own labels.
'
' Verve policy numbers have letters in them - GAF29990001 - so unlike
' United they are sent exactly as we hold them.

' Waits for something, and gives up rather than spinning.
'
' Not LoopElementUntilFound: its second loop has no counter and no pause
' in it, so an element that is present but never shown turns into a busy
' loop and Excel stops answering. Counted rather than timed, because
' Timer goes back to zero at midnight and a run can cross it.
Private Function CrownWaitFor(ByVal drv As ChromeDriver, ByVal By As Selenium.By, _
                              ByVal how As String, ByVal what As String, _
                              Optional ByVal seconds As Double = 20) As Boolean
    Dim tries As Long, most As Long
    Dim there As Boolean

    most = CLng(seconds * 4)
    If most < 1 Then most = 1

    For tries = 1 To most
        there = False

        On Error Resume Next
        If UCase$(how) = "ID" Then
            there = drv.IsElementPresent(By.ID(what))
        Else
            there = drv.IsElementPresent(By.xpath(what))
        End If
        On Error GoTo 0

        If there Then
            CrownWaitFor = True
            Exit Function
        End If

        drv.Wait 250
        DoEvents
    Next tries
End Function

' Everything after a marker, or nothing at all.
'
' Written with InStr rather than Split: Split(text, marker)(1) on text
' that does not contain the marker is a subscript error, and the only
' thing holding his version together is an On Error above it.
Private Function CrownAfter(ByVal text As String, ByVal marker As String) As String
    Dim at As Long

    at = InStr(1, text, marker, vbTextCompare)
    If at = 0 Then Exit Function

    CrownAfter = Trim$(Mid$(text, at + Len(marker)))
End Function

Private Function CrownBetween(ByVal text As String, ByVal after As String, ByVal upto As String) As String
    Dim rest As String
    Dim at As Long

    rest = CrownAfter(text, after)
    If Len(rest) = 0 Then Exit Function

    at = InStr(1, rest, upto, vbTextCompare)

    If at = 0 Then
        CrownBetween = rest
    Else
        CrownBetween = Trim$(Left$(rest, at - 1))
    End If
End Function

' The first thing in a piece of text that is really a date.
'
' "due on 9/29/2025 (see schedule)" gives 9/29/2025 and not the rest of
' the sentence - a whole sentence written into a date field on the
' website is not something anyone would notice until it mattered.
Private Function CrownFirstDate(ByVal text As String) As String
    Dim i As Long
    Dim ch As String, run As String

    For i = 1 To Len(text) + 1
        If i <= Len(text) Then ch = Mid$(text, i, 1) Else ch = " "

        If (ch >= "0" And ch <= "9") Or ch = "/" Or ch = "-" Then
            run = run & ch
        Else
            If CrownUsDate(run) > 0 Then
                CrownFirstDate = run
                Exit Function
            End If

            run = ""
        End If
    Next i
End Function

' An amount with the dollar sign and the thousands commas taken off.
Private Function CrownMoney(ByVal text As String) As String
    Dim i As Long, ch As String, out As String

    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)

        If (ch >= "0" And ch <= "9") Or ch = "." Then
            out = out & ch
        ElseIf ch = "-" And Len(out) = 0 Then
            out = "-"
        End If
    Next i

    CrownMoney = out
End Function


' Is the policy we asked for actually on the screen?
'
' Punctuation out of both sides first: the website writes GAF29990001,
' GAF-29990001 and GAF 29990001 for the same policy, and a check that says
' no to all but one of those is worse than no check.
Public Function CrownPageShows(ByVal drv As ChromeDriver, ByVal policyNo As String, _
                                Optional ByVal seconds As Double = 15) As Boolean
    Dim answer As String
    Dim wanted As String
    Dim i As Long, ch As String
    Dim tries As Long, most As Long

    For i = 1 To Len(policyNo)
        ch = UCase$(Mid$(policyNo, i, 1))

        If (ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Then wanted = wanted & ch
    Next i

    ' Too short to tell anything from - so the answer is NO.
    '
    ' This said True until 6 Oct, meaning "cannot check, carry on". On the
    ' run of 5 Oct the browser got stuck on one policy's page for two
    ' hours; every real policy number was correctly refused, but records
    ' holding "999" and "NA" sailed through this line and were written
    ' with the figures of whoever was on screen. Two customers ended up
    ' holding a third customer's payment.
    '
    ' A wrong yes costs a customer's record. A wrong no costs one policy,
    ' and it is reported rather than silent.
    If Len(wanted) < 6 Then
        CrownPageShows = False
        Exit Function
    End If

    ' Waited for, not asked once. The page is still being fetched when this
    ' is first called, and a check that runs too early says no to every
    ' policy - which looks exactly like a check that is working.
    most = CLng(seconds * 4)
    If most < 1 Then most = 1

    For tries = 1 To most
        answer = ""

        On Error Resume Next
        answer = drv.ExecuteScript( _
            "var t=(document.body?(document.body.innerText||''):'').toUpperCase()" & _
            ".replace(/[^A-Z0-9]+/g,'');" & _
            "return t.indexOf('" & wanted & "')>=0?'1':'0';")
        On Error GoTo 0

        If answer = "1" Then
            CrownPageShows = True
            Exit Function
        End If

        drv.Wait 250
        DoEvents
    Next tries
End Function


' Open the Future tab underneath Billing.
'
' Matched on the word rather than on a position, because the tab strip is
' drawn by the same control that draws the one above it and an xpath into
' it would be four levels of nothing. Links are tried before anything
' else: the <li> around the link has the same text, and clicking the <li>
' does nothing at all.
Private Function CrownVerveOpenFuture(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function pick(list){for(var i=0;i<list.length;i++){" & _
        "var t=((list[i].innerText||'')+'').replace(/\u00a0/g,' ')" & _
        ".replace(/^\s+|\s+$/g,'').toLowerCase();" & _
        "if(t.indexOf('future')===0&&t.length<24)return list[i];}return null;}" & _
        "var el=pick(document.getElementsByTagName('a'));" & _
        "if(!el)el=pick(document.querySelectorAll('span,td,li,div,button'));" & _
        "if(!el)return 'no Future tab';el.click();return 'opened';")
    On Error GoTo 0

    CrownVerveOpenFuture = answer
End Function

' The Future tab, clicked through the tab strip itself: the element whose
' own words are exactly "Future", then the tab around it (DevExpress draws
' the tab as a li or td that listens for the mouse, not the link inside).
Private Function CrownVerveFutureAgain(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function clean(s){return ((s||'')+'').replace(/\u00a0/g,' ').replace(/\s+/g,' ').trim();}" & _
        "var all=document.querySelectorAll('a,span,td,li,div');" & _
        "for(var i=0;i<all.length;i++){var e=all[i];if(clean(e.innerText).toLowerCase()!=='future')continue;" & _
        "var tab=e.closest('[class*=dxtc-tab],[class*=dxtc],li,td')||e;" & _
        "['mousedown','mouseup','click'].forEach(function(n){" & _
        "tab.dispatchEvent(new MouseEvent(n,{bubbles:true,cancelable:true,view:window}));});" & _
        "return 'clicked '+tab.tagName+(tab.className?' .'+tab.className:'');}" & _
        "return 'no Future tab';")
    If Err.Number <> 0 Then answer = "error: " & Err.Description
    On Error GoTo 0

    CrownVerveFutureAgain = answer
End Function

' What Verve did with a lookup that did not open the policy:
'   clicked  - it showed a list, this exact number was on it, and it was clicked
'   notfound - it said "Number not found"
'   list     - it showed a list without this number on it
'   ""       - something else (a stuck page) - counted towards stopping as before
Public Function CrownVerveLookupAnswer(ByVal drv As ChromeDriver, ByVal policyNo As String) As String
    Dim answer As String

    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function clean(s){return ((s||'')+'').replace(/\u00a0/g,' ').replace(/\s+/g,' ').trim();}" & _
        "var want=clean(arguments[0]).toUpperCase(),els=document.querySelectorAll('a,td,span');" & _
        "for(var i=0;i<els.length;i++){var e=els[i];if(!e.getClientRects().length)continue;" & _
        "if(clean(e.innerText).toUpperCase()!==want)continue;" & _
        "var a=e.tagName==='A'?e:(e.querySelector('a')||e);a.click();return 'clicked';}" & _
        "var t=clean(document.body?document.body.innerText:'');" & _
        "if(/number not found/i.test(t))return 'notfound';" & _
        "var seen={},m=t.match(/GAF\d{6,}/g)||[],n=0;" & _
        "for(var k=0;k<m.length;k++){if(!seen[m[k]]){seen[m[k]]=1;n++;}}" & _
        "if(n>=3)return 'list';" & _
        "return '';", policyNo))
    If Err.Number <> 0 Then answer = ""
    On Error GoTo 0

    CrownVerveLookupAnswer = answer
End Function

' Tick Combine Installments and Fees, if it is a checkbox we can reach.
'
' Worth doing - it is how he does it by hand - but never relied on. The
' page is built with DevExpress and half its checkboxes are a span with a
' background image rather than an input, so this is allowed to come back
' empty-handed and the adding up carries the day instead.
Private Function CrownVerveCombine(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function label(b){var t='';" & _
        "if(b.id){var l=document.querySelector('label[for=\""'+b.id+'\""]');" & _
        "if(l)t=l.innerText||'';}" & _
        "if(!t){var p=b.parentNode,n=0;while(p&&n<3){var x=(p.innerText||'')+'';" & _
        "if(x.length>0&&x.length<90){t=x;break;}p=p.parentNode;n++;}}" & _
        "return (t+'').toLowerCase();}" & _
        "var bs=document.querySelectorAll('input[type=checkbox]');" & _
        "for(var i=0;i<bs.length;i++){if(label(bs[i]).indexOf('combine')<0)continue;" & _
        "if(bs[i].checked)return 'already ticked';bs[i].click();return 'ticked';}" & _
        "return 'no combine box found';")
    On Error GoTo 0

    CrownVerveCombine = answer
End Function

' The Future table as plain text: rows separated by ~, cells by |.
'
' Same approach as the United result list, and for the same reason - the
' page is tables nested inside tables and every one of them contains the
' words being looked for, so the smallest one that does is the real one.
'
' Smallest alone is not enough here, and testing it against a copy of the
' page showed why: the statement sits in the same document as the future
' list, has the same four headings, and has fewer rows - so it wins on
' size and the figure written to the website is last month's instalment,
' already paid, dated in the past. So the pick is by how many lines are
' dated today or later, not by size (see inside).
Private Function CrownVerveFutureRows(ByVal drv As ChromeDriver) As String
    Dim answer As String

    ' Found by what is IN it, not by being on screen. On 17 Oct the tab
    ' click kept leaving another tab showing, so "only tables on the
    ' screen" found nothing on ten policies while the Future lines sat
    ' loaded underneath. Now every table with Due Date and Amount (and not
    ' Billed - that is the Billing Transaction History) is a candidate,
    ' and the one with the most lines dated today or later wins: that is
    ' the Future list (the Statement holds what has already been billed).
    ' Lines dated in the past are thrown out later anyway, in
    ' CrownVerveNextDue.
    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function c(s){return ((s||'')+'').replace(/ /g,' ').replace(/[|~]/g,' ').replace(/\s+/g,' ').trim();}" & _
        "function dt(s){var m=/(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s||'');return m?new Date(+m[3],m[1]-1,+m[2]):null;}" & _
        "var T=new Date();T.setHours(0,0,0,0);" & _
        "var cs=[],ts=document.getElementsByTagName('table');" & _
        "for(var i=0;i<ts.length;i++){var t=ts[i],x=(t.innerText||t.textContent||'');" & _
        "if(x.indexOf('Due Date')<0||x.indexOf('Amount')<0||/Billed/.test(x))continue;" & _
        "var trs=t.querySelectorAll('tr'),lines=[],h=-1;" & _
        "for(var r=0;r<trs.length;r++){if(trs[r].querySelector('table'))continue;var cl=trs[r].cells,ln=[];" & _
        "for(var k=0;k<cl.length;k++)ln.push(c(cl[k].innerText||cl[k].textContent));" & _
        "var j=ln.join('|');if(!j.replace(/\|/g,''))continue;" & _
        "if(h<0&&j.indexOf('Due Date')>=0&&j.indexOf('Amount')>=0){h=lines.length;}lines.push(j);}" & _
        "if(h<0)continue;var fut=0;" & _
        "for(var q=h+1;q<lines.length;q++){var d=dt(lines[q]);if(d&&d>=T)fut++;}" & _
        "cs.push({t:t,lines:lines.slice(h),fut:fut,vis:!!t.getClientRects().length,len:x.length});}" & _
        "if(!cs.length)return '';" & _
        "cs.sort(function(a,b){return (b.fut-a.fut)||((b.vis?1:0)-(a.vis?1:0))||(a.len-b.len);});" & _
        "var best=cs[0],moved=true;" & _
        "while(moved){moved=false;for(var m=0;m<cs.length;m++){var o=cs[m];" & _
        "if(o!==best&&best.t.contains(o.t)&&o.fut>0&&o.lines.length>1){best=o;moved=true;break;}}}" & _
        "return best.lines.join('~');")
    On Error GoTo 0

    CrownVerveFutureRows = answer
End Function

' The next payment out of that table.
'
' The earliest line carrying an amount above zero, plus anything else
' falling on the same day. Adding them is the point: unticked, Verve
' shows the instalment and its fee as two lines, and 143.16 arrives as
' 126.48 and 16.68. Zero and credit lines are passed over - the 0.00 on
' the line above the instalment is an Invoice/Legal Cancellation Notice,
' and reading it as a payment tells a customer who owes 143.16 that they
' owe nothing.
'
' Yesterday is not a future payment. This is only ever asked when the
' policy owes nothing today, so a line dated in the past cannot be money
' owed - it is the statement being read by mistake, and it would put a
' bill the customer has already paid back on their screen.
' "Installment For $143.16 due on 10/28/2026" from anywhere on the Verve
' billing page, or "" when it is not there.
Private Function CrownVervePageInstalment(ByVal drv As Object) As String
    Dim text As String
    Dim re As Object, hits As Object

    On Error Resume Next
    text = CStr(drv.ExecuteScript("return (document.body&&document.body.innerText)||'';"))
    On Error GoTo 0

    If Len(text) = 0 Then Exit Function

    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Global = False
    re.Pattern = "Installment For \$\s*[0-9,]+\.?[0-9]* due on [0-9]{1,2}/[0-9]{1,2}/[0-9]{4}"
    Set hits = re.Execute(Replace(Replace(text, vbCr, " "), vbLf, " "))

    If hits.Count > 0 Then CrownVervePageInstalment = CStr(hits(0).Value)
End Function

Private Function CrownVerveNextDue(ByVal rowsText As String, ByRef dueDate As String, _
                                   ByRef amount As String, ByRef note As String) As Boolean
    Dim rows() As String, header() As String, cells() As String
    Dim colDue As Long, colAmount As Long, colWhat As Long
    Dim r As Long, lines As Long
    Dim money As String, thisDate As String, what As String
    Dim total As Double

    dueDate = ""
    amount = ""

    If Len(rowsText) = 0 Then
        note = "no Future table on the page"
        Exit Function
    End If

    rows = Split(rowsText, "~")

    If UBound(rows) < 1 Then
        note = "the Future tab had no lines on it"
        Exit Function
    End If

    header = Split(rows(0), "|")
    colDue = CrownColumnOf(header, "Due Date")
    colAmount = CrownColumnOf(header, "Amount")
    colWhat = CrownColumnOf(header, "Description")

    If colDue < 0 Or colAmount < 0 Then
        note = "the Future tab did not have the columns expected"
        Exit Function
    End If

    For r = 1 To UBound(rows)
        cells = Split(rows(r), "|")

        If UBound(cells) >= colDue And UBound(cells) >= colAmount Then
            money = CrownMoney(cells(colAmount))
            thisDate = CrownFirstDate(cells(colDue))

            If Len(money) > 0 And Len(thisDate) > 0 _
               And CrownUsDate(thisDate) >= CDbl(Date) Then
                If Val(money) > 0 Then
                    If Len(dueDate) = 0 Then
                        dueDate = thisDate

                        If colWhat >= 0 And UBound(cells) >= colWhat Then
                            what = Trim$(cells(colWhat))
                        End If
                    End If

                    ' Every line falling on the same day, wherever it sits
                    ' in the table. Walked to the end rather than stopped
                    ' at the first different date, so an out-of-order row
                    ' cannot quietly drop a fee.
                    If thisDate = dueDate Then
                        total = total + Val(money)
                        lines = lines + 1
                    End If
                End If
            End If
        End If
    Next r

    If lines = 0 Then
        note = "nothing still to come on the Future tab"
        Exit Function
    End If

    amount = Format$(total, "0.00")

    note = "next payment from the Future tab"

    If Len(what) > 0 Then note = note & " - " & what

    If lines > 1 Then note = note & ", " & lines & " lines added together"

    CrownVerveNextDue = True
End Function


' Could this be a policy number at all?
'
' Asked before anything is typed into the carrier's site, so a record
' holding "999", "NA" or a blank gets a plain note rather than a lookup
' that cannot be verified afterwards. Six characters and four digits is
' below every real number any of these carriers issues - GAF29990001 has
' ten of each - and comfortably above the junk.
Private Function CrownLooksLikePolicy(ByVal policyNo As String) As Boolean
    Dim i As Long, ch As String
    Dim kept As String, digits As Long

    For i = 1 To Len(policyNo)
        ch = UCase$(Mid$(policyNo, i, 1))

        If (ch >= "0" And ch <= "9") Then
            kept = kept & ch
            digits = digits + 1
        ElseIf ch >= "A" And ch <= "Z" Then
            kept = kept & ch
        End If
    Next i

    CrownLooksLikePolicy = (Len(kept) >= 6 And digits >= 4)
End Function

' Get back to a page that has the quick lookup on it.
'
' Verve stops answering the lookup box now and then - a bad number, a
' session that has gone stale, a dialog nobody saw. Until 6 Oct nothing
' noticed, and a run would carry on asking a dead page for two hours.
'
' URL_9 is Verve's SIGN-IN page. Going back to it, as this did until 18
' Oct, left the run sitting on the sign-in form waiting for a lookup box
' that only exists once signed in - the run of 17 Oct stopped 97 policies
' early that way, right after the first "Number not found". Now: if the
' sign-in form is what comes up, sign in again, then wait for the lookup.
' The same digits under Verve's other letters ("GAF20005297" typed for
' "GAH20005297"). The number that opens, or "" - and back to a clean page.
Private Function CrownVerveOtherPrefix(ByVal drv As ChromeDriver, ByVal By As Selenium.By, _
                                       ByVal wsInput As Worksheet, ByVal policyNo As String) As String
    Dim Keys As New Selenium.Keys
    Dim digits As String, alt As String, ans As String, p As Variant

    digits = CrownDigits(policyNo)
    If Len(digits) < 6 Or UCase$(Left$(policyNo, 2)) <> "GA" Then Exit Function

    On Error Resume Next
    For Each p In Array("GAH", "GAF", "GAI")
        alt = CStr(p) & digits

        If StrComp(alt, policyNo, vbTextCompare) <> 0 Then
            If Not CrownVerveRecover(drv, By, wsInput) Then Exit Function

            EnterData drv, Keys, VERVE_LOOKUP_BOX, alt, "ID", "", True
            ClickElement drv, VERVE_LOOKUP_GO, "ID"

            If Not CrownPageShows(drv, alt, 4) Then
                ans = CrownVerveLookupAnswer(drv, alt)
                If ans = "clicked" Then
                    WaitForPopupToDisappear drv, 15000
                    drv.Wait 800
                End If
            End If

            If CrownPageShows(drv, alt) Then
                CrownVerveOtherPrefix = alt
                Exit Function
            End If
        End If
    Next p

    CrownVerveRecover drv, By, wsInput
    Err.Clear
End Function

Private Function CrownVerveRecover(ByVal drv As ChromeDriver, ByVal By As Selenium.By, _
                                   ByVal wsInput As Worksheet) As Boolean
    Dim Keys As New Selenium.Keys
    Dim started As Date
    Dim signedIn As Boolean

    On Error Resume Next
    drv.Get wsInput.Range("URL_9").value
    On Error GoTo 0

    started = Now

    Do
        If drv.IsElementPresent(By.ID(VERVE_LOOKUP_BOX)) Then
            CrownVerveRecover = True

            Exit Function
        End If

        If Not signedIn And drv.IsElementPresent(By.ID(VERVE_SIGNIN_BOX)) Then
            On Error Resume Next
            EnterData drv, Keys, VERVE_SIGNIN_BOX, wsInput.Range("USER_2").value, "ID", "", True
            EnterData drv, Keys, "LoginControl_PasswordTextBox", wsInput.Range("PASS_2").value, "ID", "", True
            ClickElement drv, "LoginControl_LoginLinkButton", "ID"
            On Error GoTo 0
            signedIn = True
        End If

        drv.Wait 700
        DoEvents
    Loop While (Now - started) * 86400 < 75
End Function


' Verve has signed this browser out (its sign-in form is on screen).
Private Function CrownVerveSignedOut(ByVal drv As ChromeDriver, ByVal By As Selenium.By) As Boolean
    On Error Resume Next
    CrownVerveSignedOut = drv.IsElementPresent(By.ID(VERVE_SIGNIN_BOX)) _
                          And Not drv.IsElementPresent(By.ID(VERVE_LOOKUP_BOX))
End Function


' Everything on the page that could possibly be the Future tab, and the
' headings of every table on it.
'
' Not a guess at a selector - the page's own words, brought back so they
' can be read by somebody who can see them. Three goes at guessing from a
' screenshot have each looked right and each been wrong; this is cheaper
' than a fourth.
Private Function CrownVerveLook(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function clean(s){return ((s||'')+'')" & _
        ".replace(/\s+/g,' ').replace(/^ | $/g,'');}" & _
        "var out=[],rest=[],seen={};" & _
        "var all=document.querySelectorAll('a,span,td,li,div,button');" & _
        "for(var i=0;i<all.length;i++){var t=clean(all[i].innerText);" & _
        "if(!t||t.length>26)continue;if(all[i].getElementsByTagName('*').length>2)continue;" & _
        "if(seen[t])continue;seen[t]=1;" & _
        "if(/future|statement|billing|installment|session/i.test(t))out.push(t);" & _
        "else if(rest.length<40)rest.push(t);}" & _
        "out=out.concat(rest);" & _
        "var tabs=document.getElementsByTagName('table'),heads=[];" & _
        "for(var j=0;j<tabs.length;j++){var r=tabs[j].rows[0];if(!r)continue;" & _
        "if(!tabs[j].getClientRects().length)continue;var cells=[];" & _
        "for(var c=0;c<r.cells.length;c++){cells.push(clean(r.cells[c].innerText));}" & _
        "var line=cells.join(' / ');if(line.replace(/[ \/]/g,'')==='')continue;" & _
        "heads.push(tabs[j].rows.length+' rows: '+line.substring(0,150));" & _
        "if(heads.length>12)break;}" & _
        "return 'WORDS ON THE PAGE: '+out.join(' | ')+String.fromCharCode(10)+" & _
        "'TABLES ON SCREEN: '+(heads.length?heads.join(String.fromCharCode(10)):'(none)');")
    On Error GoTo 0

    CrownVerveLook = answer
End Function

' The sheet those notes go on, made only if something needs writing down.
Private Function CrownLookSheet(ByRef ws As Worksheet, ByRef row As Long) As Boolean
    If Not ws Is Nothing Then
        CrownLookSheet = True
        Exit Function
    End If

    Set ws = CrownSheet("VerveLook")
    ws.Cells.ClearContents
    ws.Range("A1:C1").value = Array("Record number", "Policy number", "What the page says")
    ws.Columns(3).ColumnWidth = 120
    ws.Columns(3).WrapText = False
    row = 2

    CrownLookSheet = True
End Function


' Press OK on Verve's "Session Expiring" box.
'
' It was on all ten pages the VerveLook sheet recorded. It is a modal, so
' until it is dismissed every click lands on it rather than on the tab
' underneath - which is why the Future tab was never reached.
'
' Scoped to the box itself. There is an OK on other things on that site
' and pressing the wrong one would confirm something nobody asked to
' confirm, so the button has to be inside an element whose own text
' mentions an expiring session.
'
' "The smallest element whose text matches" is not enough, and the first
' version of this was wrong for exactly that reason: the smallest match
' is usually the LABEL - a div holding the words "Session Expiring" and
' nothing else. The element wanted is the smallest one that both says it
' AND has something pressable in it.
Public Function CrownVerveKeepAlive(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = drv.ExecuteScript( _
        "function clean(s){return ((s||'')+'').replace(/\s+/g,' ')" & _
        ".replace(/^ | $/g,'');}" & _
        "function okIn(el){var hits=el.querySelectorAll('input,button,a,span,td');" & _
        "for(var j=0;j<hits.length;j++){var w=clean(hits[j].innerText||hits[j].value);" & _
        "if(!w)continue;w=w.toLowerCase();" & _
        "if(w==='ok'||w==='continue'||w==='yes'||w==='keep working')return hits[j];}" & _
        "return null;}" & _
        "var best=null,small=0,btn=null,sawWords=false;" & _
        "var all=document.querySelectorAll('div,table,form,section');" & _
        "for(var i=0;i<all.length;i++){var el=all[i],t=clean(el.innerText);" & _
        "if(!/session\s*expir/i.test(t))continue;" & _
        "if(t.length>400)continue;" & _
        "if(!el.getClientRects().length)continue;" & _
        "sawWords=true;" & _
        "var b=okIn(el);if(!b)continue;" & _
        "if(best===null||t.length<small){best=el;small=t.length;btn=b;}}" & _
        "if(btn){btn.click();" & _
        "return 'pressed '+clean(btn.innerText||btn.value).toLowerCase();}" & _
        "return sawWords?'session box with no OK on it':'no session box';")
    On Error GoTo 0

    CrownVerveKeepAlive = answer
End Function


Public Sub CrownVervePaymentDue()
    Dim found As String
    Dim drv As ChromeDriver, clsDrv As Chrm
    Dim By As New Selenium.By
    Dim Keys As New Selenium.Keys
    Dim wsInput As Worksheet, ws As Worksheet
    Dim policies As Collection, parts As Variant
    Dim recordId As String, policyNo As String
    Dim activity As String, dueAmount As String, dueDate As String
    Dim cancelDate As String, policyStatus As String
    Dim answer As String, note As String
    Dim names As Variant, values As Variant
    Dim statuses As Object
    Dim reported As String, reportNote As String, cancelledOn As String
    Dim futureNote As String, futureDate As String, futureAmount As String
    Dim missed As Long, stopped As Boolean, badNumber As Long
    Dim futureRows As String
    Dim sessionNote As String
    Dim dismissed As Long
    Dim wrongNo As String, altNo As String, wrongList As String, wrongCount As Long
    Dim look As Long, looked As Long
    Dim pageWords As String, quiet As Long
    Dim stmtCancel As String
    Dim notOpened As Long
    Dim endedOn As String, expiredSet As Long
    Dim finished As Object, finishedWhy As String, rested As Long
    Dim renewals As Collection, sameNo As Object, madeCount As Long
    Dim verveNotes As Object, between As String, tries As Long
    Dim termEff As String, termExp As String, termOpen As Boolean, noKey As String
    Dim verveSays As String
    Dim msgCancel As String     ' 15 Dec: "Policy Cancelled Effective: 9/26/2026" under Policy Messages
    Dim siteEnds As Double
    Dim lookupAnswer As String
    Dim signedBackIn As Long
    Dim wsLook As Worksheet, lookRow As Long
    Dim row As Long, done As Long, blank As Long, skipped As Long
    Dim i As Long

    Set wsInput = ThisWorkbook.Worksheets("Input")

    Set policies = CrownPolicyRows("Verve")

    If policies.Count = 0 Then
        CrownPayBox "No Trisura (Verve) policies came back from the website.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    If CrownPayBox(policies.Count & " Trisura (Verve) policies to look up, about " & _
              Int(policies.Count / 8) + 1 & " minutes." & vbCrLf & vbCrLf & _
              "Carry on?", vbYesNo + vbQuestion, "Crown Superior", vbYes) <> vbYes Then
        Exit Sub
    End If

    Set ws = CrownSheet("VervePayments")
    ws.Cells.ClearContents
    ws.Columns(2).NumberFormat = "@"
    ws.Range("A1:H1").value = Array("Record number", "Policy number", "Amount due", "Due date", _
                                    "Cancel date", "Policy status", "When", "What happened")
    row = 2

    ' Policies Verve showed as long finished on an earlier run.
    Set finished = CrownVerveFinishedList()

    ' 8 Nov (Tony, Angela Scott GAF20088946): Verve renews under the SAME
    ' number - renewed 7/15 for six months, while the website held only the
    ' Jan-Jul term. The latest policy period the website holds for each
    ' number, so a new term already on the site is not added a second time.
    Set renewals = New Collection
    Set verveNotes = CreateObject("Scripting.Dictionary")
    Set sameNo = CreateObject("Scripting.Dictionary")
    sameNo.CompareMode = vbTextCompare

    For i = 1 To policies.Count
        parts = policies(i)
        noKey = Replace(Replace(Trim$(CStr(parts(2))), " ", ""), Chr$(160), "")
        siteEnds = 0
        If UBound(parts) >= 14 Then siteEnds = CrownUsDate(CStr(parts(14)))

        If Len(noKey) > 0 Then
            If Not sameNo.Exists(noKey) Then
                sameNo.Add noKey, siteEnds
            ElseIf siteEnds > sameNo(noKey) Then
                sameNo(noKey) = siteEnds
            End If
        End If
    Next i

    Set clsDrv = New Chrm
    Set clsDrv.ChrmDriver = New ChromeDriver
    Set drv = clsDrv.ChrmDriver

    On Error Resume Next
    drv.AddArgument "--blink-settings=imagesEnabled=false"
    drv.AddArgument "--disable-gpu"
    drv.AddArgument "--disable-extensions"
    drv.AddArgument "--disable-popup-blocking"
    drv.AddArgument "--disable-notifications"
    drv.AddArgument "--force-device-scale-factor=0.80"
    drv.Start
    On Error GoTo 0

    ' Chrome did not start (usually: Chrome updated, chromedriver is old) - say so in words.
    If Not CrownChromeOk(drv) Then Exit Sub

    drv.Get wsInput.Range("URL_9").value

    If Not CrownWaitFor(drv, By, "ID", "LoginControl_LoginNameTextBox", 40) Then
        CrownPayBox "Verve did not show its sign-in page. Nothing has been changed.", _
               vbExclamation, "Crown Superior"
        Exit Sub
    End If

    EnterData drv, Keys, "LoginControl_LoginNameTextBox", wsInput.Range("USER_2").value, "ID", "", True
    EnterData drv, Keys, "LoginControl_PasswordTextBox", wsInput.Range("PASS_2").value, "ID", "", True
    ClickElement drv, "LoginControl_LoginLinkButton", "ID"

    ' The statuses first, from the Amount Due report - the only place
    ' Verve says what a policy's status is. If any of that does not go to
    ' plan it says so and the run carries on; the status worked out from
    ' the billing line is worse than the report, not useless.
    Set statuses = CrownVerveStatuses(drv, By, Keys, wsInput, reportNote)

    ' The quick lookup box sits in the header of every page once signed
    ' in, which is what lets this ask for one policy after another
    ' without navigating back to anything.
    If Not CrownWaitFor(drv, By, "ID", VERVE_LOOKUP_BOX, 60) Then
        ' 15 Dec (Tony: "looks like verve didnt run at all"): the second sign-in
        ' after the Amount Due report did not land on a page with the lookup.
        ' Once more: sign in again in this window, then try the first window.
        CrownVerveBackToLookup drv, By, Keys, wsInput
    End If

    If Not CrownWaitFor(drv, By, "ID", VERVE_LOOKUP_BOX, 30) Then
        CrownPayBox "Signed in, but the quick policy lookup never appeared (" & CrownVervePageName(drv) & "). " & _
               "Nothing has been changed.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    For i = 1 To policies.Count
        parts = policies(i)
        recordId = parts(0)
        policyNo = Trim$(CStr(parts(2)))

        ' "GAF 29990002" with a space is how the run of 12 Oct stuck: Verve's
        ' lookup did not open it, and the eight after it failed too. Verve
        ' itself never writes a space in a policy number.
        policyNo = Replace(Replace(policyNo, " ", ""), Chr$(160), "")

        If Len(policyNo) = 0 Then GoTo NextVerve

        ' Not a policy number, so it is not looked up. Written down rather
        ' than passed over in silence - a record holding "999" is something
        ' he wants to know about and fix at his end.
        If Not CrownLooksLikePolicy(policyNo) Then
            ws.Cells(row, 1).value = recordId
            ws.Cells(row, 2).value = policyNo
            ws.Cells(row, 8).value = "that is not a policy number - nothing looked up, nothing written"
            badNumber = badNumber + 1
            row = row + 1
            GoTo NextVerve
        End If

        If CrownLongCancelled(parts, cancelledOn) Then
            ws.Cells(row, 1).value = recordId
            ws.Cells(row, 2).value = policyNo
            ws.Cells(row, 8).value = "skipped - cancelled since " & cancelledOn
            skipped = skipped + 1
            row = row + 1
            GoTo NextVerve
        End If

        ' Verve itself showed this one as long finished on an earlier run -
        ' not looked up again until a month has gone by.
        '
        ' 8 Nov: the list goes by policy number, and Verve renews under the
        ' same number - so a record whose own term is still running is never
        ' passed over on account of an older term. And an old term the
        ' website still shows running is looked up after all (it used to be
        ' written Expired unseen): it may have renewed.
        termOpen = False
        If UBound(parts) >= 14 Then termOpen = (CrownUsDate(CStr(parts(14))) >= CDbl(Date))
        endedOn = CrownPeriodEnded(parts)

        If CrownVerveRests(finished, policyNo, finishedWhy) And Not termOpen _
           And Not (Len(endedOn) > 0 And CrownActiveWord(CrownSiteStatus(parts))) _
           And Not (InStr(1, finishedWhy, "no policy with this number", vbTextCompare) > 0 _
                    And InStr(1, finishedWhy, "GAH, GAF and GAI", vbTextCompare) = 0) Then
            ws.Cells(row, 1).value = recordId
            ws.Cells(row, 2).value = policyNo
            ws.Cells(row, 8).value = "skipped - " & finishedWhy
            rested = rested + 1
            row = row + 1
            GoTo NextVerve
        End If

        ' (5 Nov to 8 Nov a term that ended over 60 days ago was not looked up
        ' at all, on the word that renewals come under a new number. Verve's
        ' do not - Angela Scott was written Expired that way while renewed.
        ' Every term is looked up now; Verve's own waits are limited to 30
        ' seconds since 5 Nov, which is what stood the 4 Nov run still.)

        activity = ""
        verveSays = ""
        wrongNo = ""
        dueAmount = ""
        dueDate = ""
        cancelDate = ""
        policyStatus = ""
        stmtCancel = ""
        note = ""
        futureNote = ""
        futureDate = ""
        futureAmount = ""

        On Error Resume Next

        ' Before anything is typed. The box is modal, so a lookup typed
        ' underneath it goes nowhere and every policy after that reads the
        ' page we were already on.
        sessionNote = CrownVerveKeepAlive(drv)

        If Left$(sessionNote, 7) = "pressed" Then
            drv.Wait 600
            dismissed = dismissed + 1
        End If

        ' Signed out (Verve does that after a while, and after some
        ' errors): sign back in before typing a number into nothing.
        If CrownVerveSignedOut(drv, By) Then
            If CrownVerveRecover(drv, By, wsInput) Then
                signedBackIn = signedBackIn + 1
                missed = 0
            End If
        End If

        EnterData drv, Keys, VERVE_LOOKUP_BOX, policyNo, "ID", "", True
        ClickElement drv, VERVE_LOOKUP_GO, "ID"

        ' Verve sometimes answers with a list of policies rather than the
        ' policy itself. If this number is on that list, open it from there.
        lookupAnswer = ""
        If Not CrownPageShows(drv, policyNo, 4) Then
            lookupAnswer = CrownVerveLookupAnswer(drv, policyNo)

            If lookupAnswer = "clicked" Then
                WaitForPopupToDisappear drv, 15000
                drv.Wait 800
            End If
        End If

        ' 23 Nov (Tony: "GAH20005297 I had it as GAF20005297 ... this is a
        ' policy that should have been matched and updated or just made me
        ' aware of it"). Not found: the same digits under Verve's other
        ' letters (GAH / GAF / GAI) are tried before giving up.
        If lookupAnswer = "notfound" Or lookupAnswer = "list" Then
            altNo = CrownVerveOtherPrefix(drv, By, wsInput, policyNo)

            If Len(altNo) > 0 Then
                wrongNo = policyNo
                policyNo = altNo
                lookupAnswer = ""
            End If
        End If

        If lookupAnswer = "notfound" Or lookupAnswer = "list" Then
            ' Verve answered - it simply has no policy of this number to
            ' open. Not a stuck page, so it does not count towards stopping.
            note = IIf(lookupAnswer = "notfound", _
                       "Verve has no policy with this number (Number not found) - nothing written", _
                       "Verve listed other policies but not this number - nothing written")

            ' Back to a clean page, so that answer cannot still be on screen
            ' when the next number is looked up and be read as its answer.
            If CrownVerveRecover(drv, By, wsInput) Then
                missed = 0
            Else
                lookupAnswer = ""
                missed = missed + 1
                note = note & " - then Verve stopped answering"
                If missed >= CONSECUTIVE_BEFORE_GIVING_UP Then stopped = True
            End If
        ElseIf Not CrownPageShows(drv, policyNo) Then
            ' Verve is still showing whatever it was showing before. Reading
            ' it would put this customer's record on another customer's
            ' figures, which is exactly what happened on United.
            note = "Verve did not open this policy - nothing written"
            missed = missed + 1

            ' What was on screen instead, for the first few - the last run
            ' stopped on eight of these and there was nothing to look at.
            If notOpened < 3 Then
                If CrownLookSheet(wsLook, lookRow) Then
                    wsLook.Cells(lookRow, 1).value = recordId
                    wsLook.Cells(lookRow, 2).value = policyNo
                    wsLook.Cells(lookRow, 3).value = "DID NOT OPEN - this is what was on screen instead" _
                        & vbCrLf & CrownVerveLook(drv)
                    lookRow = lookRow + 1
                    notOpened = notOpened + 1
                End If
            End If

            ' A few in a row is not bad luck, it is a stuck page. Go back to
            ' the start and see whether the lookup comes back; if it does
            ' not, stop rather than spend two hours asking a dead page.
            If missed = CONSECUTIVE_BEFORE_RELOAD Then
                If CrownVerveRecover(drv, By, wsInput) Then
                    note = note & " - went back to the start to clear it"
                Else
                    note = note & " - Verve stopped answering"
                End If
            ElseIf missed >= CONSECUTIVE_BEFORE_GIVING_UP Then
                note = note & " - stopping, Verve is not answering"
                stopped = True
            End If
        ElseIf CrownWaitFor(drv, By, "XPATH", VERVE_BILLING_TAB, 25) Then
            ' The term Verve has now (Policy Info opens first): Effective / Expiration.
            termEff = ""
            termExp = ""
            found = CrownVerveTermDates(drv)

            ' 16 Nov (Tony, Joyee Myers): the dates can draw a moment after the
            ' tabs - read again for up to 5 seconds before going on without them.
            For tries = 1 To 5
                If CrownUsDate(CrownPart(found, 1)) > 0 Then Exit For
                drv.Wait 1000
                found = CrownVerveTermDates(drv)
            Next tries

            termEff = CrownPart(found, 0)
            termExp = CrownPart(found, 1)
            verveSays = CrownVerveStatusWord(CrownPart(found, 2))
            msgCancel = CrownPart(found, 3)

            ClickElement drv, VERVE_BILLING_TAB, "XPATH"
            drv.Wait 1000

            ' Verve draws a grey panel over the figures while it fetches
            ' them. Reading underneath it gives the last policy's numbers.
            If Not WaitForPopupToDisappear(drv, 20000) Then
                note = "Verve was still loading after twenty seconds"
            End If

            drv.Wait 400

            ' Checked again after the tab has loaded: the first check was of
            ' the page before this one.
            If Not CrownPageShows(drv, policyNo, 5) Then
                note = "the billing tab was showing another policy - nothing written"
                GoTo VerveWrite
            End If

            activity = TryGetText(drv, VERVE_ACTIVITY, "ID", 3, 300)

            ' 28 Oct (Tony): the instalment can be on the page even when this
            ' label says something else - it is looked for anywhere on the
            ' billing page before the run falls back to the balance.
            If InStr(1, activity, "Installment For", vbTextCompare) = 0 Then
                found = CrownVervePageInstalment(drv)
                If Len(found) > 0 Then activity = found
            End If

            If InStr(1, activity, "Installment For", vbTextCompare) > 0 Then
                dueAmount = CrownMoney(CrownBetween(activity, "Installment For $", " due on"))
                dueDate = CrownFirstDate(CrownAfter(activity, "due on"))
                policyStatus = "Active"
            ElseIf InStr(1, activity, "Cancel Date:", vbTextCompare) > 0 Then
                cancelDate = CrownFirstDate(CrownAfter(activity, "Cancel Date:"))
                dueDate = CrownFirstDate(TryGetText(drv, VERVE_DUE_DATE, "ID", 3, 300))
                dueAmount = CrownMoney(TryGetText(drv, VERVE_BALANCE, "ID", 3, 300))
                policyStatus = "Cx Notice"
            ElseIf Len(Trim$(activity)) > 0 Then
                ' Something else on that line. The two labels still hold
                ' the figures; the status is left as it is rather than
                ' guessed at from wording nobody has seen yet.
                dueDate = CrownFirstDate(TryGetText(drv, VERVE_DUE_DATE, "ID", 3, 300))
                dueAmount = CrownMoney(TryGetText(drv, VERVE_BALANCE, "ID", 3, 300))
                note = "Verve said: " & Left$(activity, 80)
            End If

            ' 21 Oct, Aleman GAF20095788: the report called it "Reinstatement"
            ' (its last transaction, not its status) while the statement ends
            ' "Cancellation Premium Eff. 09/03/2026 ... Final Cancellation
            ' Notice" with no payment since. When there is no instalment
            ' coming, the statement's last lines decide: a cancellation with
            ' nothing after it is Cancelled, on that date.
            If InStr(1, activity, "Installment For", vbTextCompare) = 0 Then
                stmtCancel = CrownVerveStatementCancel(drv)
                If Len(stmtCancel) > 0 Then
                    policyStatus = "Cancelled"
                    cancelDate = stmtCancel
                    note = Trim$(note & " statement ends in a cancellation eff. " & stmtCancel & " with no payment since")
                End If

                ' 15 Dec (Tony, Dana Nickles GAF20102516: cancelled since 26 Sep but
                ' still "New Business" on the website): Verve's Policy Info says it
                ' in red under Policy Messages - "Policy Cancelled Effective:
                ' 9/26/2026 ... Non-Payment Cancellation". No instalment coming and
                ' that date passed: Cancelled, on that date.
                If Len(policyStatus) = 0 Or CrownIsTransactionWord(policyStatus) Or policyStatus = "Cx Notice" Then
                    If Len(msgCancel) > 0 And CrownUsDate(msgCancel) > 0 And CrownUsDate(msgCancel) <= Date Then
                        policyStatus = "Cancelled"
                        cancelDate = CrownFirstDate(msgCancel)
                        If Len(cancelDate) = 0 Then cancelDate = msgCancel
                        note = Trim$(note & " Verve's Policy Messages: cancelled effective " & msgCancel)
                    End If
                End If
            End If

            ' Nothing owed today does not mean nothing owed. The
            ' billing line is about now; the Future tab is where the next
            ' instalment is, and that is the figure the customer wants to
            ' see on the website.
            '
            ' Only consulted when today is clear. A policy in arrears owes
            ' that money now and today's figure has to win.
            ' "Next Activity: NONE" with "Future Premium $0.00" is Verve saying
            ' nothing is scheduled at all - paid up, or the term is over.
            ' There is no Future table to find on those, and the last run
            ' counted all ten of them as pages it could not read.
            pageWords = ""
            If UCase$(Trim$(activity)) = "NONE" Then
                pageWords = CStr(drv.ExecuteScript("return (document.body&&document.body.innerText)||'';"))
                pageWords = Replace(Replace(pageWords, vbCr, " "), vbLf, " ")
            End If

            If InStr(1, pageWords, "Future Premium $0.00", vbTextCompare) > 0 Then
                note = "nothing scheduled at Verve (Next Activity NONE, Future Premium $0.00)"
                quiet = quiet + 1
            ElseIf Val("0" & dueAmount) <= 0 Then
                ' And again here. The billing tab is a fresh request, and
                ' the box can come back between one and the next.
                If Left$(CrownVerveKeepAlive(drv), 7) = "pressed" Then
                    drv.Wait 600
                    dismissed = dismissed + 1
                End If

                futureNote = CrownVerveOpenFuture(drv)

                If futureNote = "opened" Then
                    WaitForPopupToDisappear drv, 15000
                    drv.Wait 600

                    ' Ticked if it can be found, which is his way of doing
                    ' it. The adding up below does not depend on it.
                    If CrownVerveCombine(drv) = "ticked" Then
                        WaitForPopupToDisappear drv, 15000
                        drv.Wait 600
                    End If

                    ' The same check again. Everything read from here on
                    ' is written against this customer's record and a tab
                    ' that quietly reloaded somebody else is how seventy
                    ' records ended up on one policy's figures.
                    If Not CrownPageShows(drv, policyNo, 5) Then
                        futureNote = "the Future tab was showing another policy - not read"
                    Else
                        ' Asked more than once. The panel is fetched in the
                        ' background, so the first look can be at a page
                        ' that has not finished arriving - which reads
                        ' exactly like a page with nothing on it.
                        futureRows = ""

                        For look = 1 To FUTURE_LOOKS
                            futureRows = CrownVerveFutureRows(drv)
                            If Len(futureRows) > 0 Then Exit For
                            drv.Wait 900
                            DoEvents
                        Next look

                        ' On some policies the click above lands but the tab
                        ' never switches - the VerveLook sheet showed the
                        ' Statement still on screen with the Future lines
                        ' loaded underneath. Once more, through the tab itself.
                        If Len(futureRows) = 0 Then
                            If Left$(CrownVerveFutureAgain(drv), 7) = "clicked" Then
                                WaitForPopupToDisappear drv, 15000
                                drv.Wait 900

                                If CrownPageShows(drv, policyNo, 5) Then
                                    For look = 1 To FUTURE_LOOKS
                                        futureRows = CrownVerveFutureRows(drv)
                                        If Len(futureRows) > 0 Then Exit For
                                        drv.Wait 900
                                        DoEvents
                                    Next look
                                End If
                            End If
                        End If

                        If CrownVerveNextDue(futureRows, futureDate, futureAmount, futureNote) Then
                            dueAmount = futureAmount
                            dueDate = futureDate
                        End If
                    End If
                End If

                note = Trim$(note & " " & futureNote)

                ' Nothing readable. Write down what IS on the page, for the
                ' first few only - enough to see the shape of it without
                ' turning the run into a transcript.
                If Len(futureAmount) = 0 And looked < PAGES_TO_WRITE_DOWN Then
                    If CrownLookSheet(wsLook, lookRow) Then
                        wsLook.Cells(lookRow, 1).value = recordId
                        wsLook.Cells(lookRow, 2).value = policyNo
                        wsLook.Cells(lookRow, 3).value = futureNote _
                            & vbCrLf & "session box: " & sessionNote _
                            & vbCrLf & CrownVerveLook(drv)
                        lookRow = lookRow + 1
                        looked = looked + 1
                    End If
                End If
            End If

            ' 27 Oct (Tony, Antwene Wilson): a balance below zero is the
            ' account in credit, not a payment due. When the Future tab gave
            ' no instalment to put in its place it went to the website as
            ' -12.00. It is never sent as a number: N/A until a real one comes.
            If Left$(Trim$(dueAmount), 1) = "-" Then
                note = Trim$(note & " Verve shows a credit of " & dueAmount & " and no instalment to come - sent as N/A")
                dueAmount = "N/A"
                dueDate = ""
            End If

            ' What the report says beats what the billing line implies.
            reported = ""

            If statuses.Exists(UCase$(policyNo)) Then
                reported = Trim$(CStr(statuses(UCase$(policyNo))))
            ElseIf statuses.Exists(CrownDigits(policyNo)) Then
                reported = Trim$(CStr(statuses(CrownDigits(policyNo))))
            End If

            ' The report's word only when it is a status: "Reinstatement",
            ' "New Business", "Renewal" are what last HAPPENED to the policy.
            ' And never over a cancellation the statement itself shows.
            If Len(reported) > 0 And Len(stmtCancel) = 0 And Not CrownIsTransactionWord(reported) Then policyStatus = reported

            ' 10 Nov: when the billing line gave no status, Verve's own Policy
            ' Status line does ("Policy is Currently In-Force") - never a guess.
            If Len(policyStatus) = 0 And Len(verveSays) > 0 Then policyStatus = verveSays

            ' The policy period on the website has ended (4 Nov). With no
            ' instalment coming at Verve it is over: Expired, whatever the
            ' report's word was. If Verve is still billing it, the period on
            ' the website is the thing to check - said, not changed.
            endedOn = CrownPeriodEnded(parts)

            ' 16 Nov (Tony, Joyee Myers GAF20079256): the period on the website
            ' has ended and Policy Info gave no later term - Verve's Policy
            ' History tab is asked for the newest term before calling it Expired.
            If Len(endedOn) > 0 And CrownUsDate(termExp) <= CrownUsDate(endedOn) + 7 Then
                found = CrownVerveLatestTerm(drv)

                If CrownUsDate(CrownPart(found, 1)) > CrownUsDate(endedOn) + 7 Then
                    termEff = CrownPart(found, 0)
                    termExp = CrownPart(found, 1)
                    note = Trim$(note & " (term read off Policy History)")
                End If
            End If

            ' 8 Nov: unless Verve's term ends later than this record's - it
            ' renewed under the same number. This record is the old term
            ' (Expired, nothing due on it); the new term gets a record of its
            ' own, copied from this one, unless the website has it already.
            If Len(endedOn) > 0 And CrownUsDate(termExp) > CrownUsDate(endedOn) + 7 Then
                noKey = policyNo

                If sameNo.Exists(noKey) And sameNo(noKey) >= CrownUsDate(termExp) - 7 Then
                    note = Trim$(note & " renewed at Verve under the same number (" & termEff & " to " & termExp & _
                                 ") - that term is already on the website as another record")
                Else
                    renewals.Add Array(recordId, policyNo, termEff, termExp, dueAmount, dueDate, cancelDate, _
                                       policyStatus, _
                                       Trim$(CStr(parts(4)) & " " & CStr(parts(5))), policyNo)

                    ' 12 Nov (Tony: "each company ... can each have terms in-between"):
                    ' the terms between the website's and the current one, off
                    ' Verve's Policy History tab, into the new record's ADMIN NOTES.
                    between = CrownVerveTermsBetween(drv, CrownUsDate(endedOn), CrownUsDate(termEff), policyNo)
                    If Len(between) > 0 Then
                        verveNotes(recordId) = "Terms in between at Verve (not added as records): " & between
                        note = Trim$(note & " - in between: " & between)
                    End If
                    sameNo(noKey) = CrownUsDate(termExp)        ' so one run cannot offer it twice
                    note = Trim$(note & " RENEWED at Verve under the same number: new term " & termEff & " to " & termExp)
                End If

                dueAmount = ""
                dueDate = ""
                cancelDate = ""
                policyStatus = "Expired"
                note = Trim$(note & " - this record is the term that ended " & endedOn & ", so Expired")
                expiredSet = expiredSet + 1

                ' Passed over by number from now on - safe, because a record
                ' whose own term is running is never passed over.
                CrownVerveRemember policyNo, "renewed under the same number - the new term " & termEff & " to " & termExp & " is its own record"
                endedOn = ""
            End If

            If Len(endedOn) > 0 Then
                If InStr(1, activity, "Installment For", vbTextCompare) > 0 Then
                    note = Trim$(note & " the website's policy period ended " & endedOn & _
                                 " but Verve still bills it - check the period on the website")
                ElseIf Len(policyStatus) = 0 Or CrownActiveWord(policyStatus) Then
                    policyStatus = "Expired"
                    note = Trim$(note & " policy period ended " & endedOn & " and nothing is due at Verve - Expired" & _
                                 IIf(Len(termExp) > 0, " (Verve's term: " & termEff & " to " & termExp & ")", " (Verve showed no term dates)"))
                    expiredSet = expiredSet + 1
                End If
            End If
        Else
            note = "no policy of that number at Verve"
        End If

VerveWrite:
        On Error GoTo 0

        ws.Cells(row, 1).value = recordId
        ws.Cells(row, 2).value = policyNo

        If Len(wrongNo) > 0 Then
            ws.Cells(row, 2).value = wrongNo & " -> " & policyNo
            note = "WRONG POLICY NUMBER on the website: it says " & wrongNo & ", Verve has " & policyNo & _
                   " (same digits) - read from Verve's " & policyNo & "; please correct the number on the website. " & note
            wrongCount = wrongCount + 1
            wrongList = wrongList & vbCrLf & "  record " & recordId & ": website " & wrongNo & " -> Verve " & policyNo
        End If
        ws.Cells(row, 3).value = dueAmount
        ws.Cells(row, 4).value = dueDate
        ws.Cells(row, 5).value = cancelDate
        ws.Cells(row, 6).value = policyStatus
        ws.Cells(row, 7).value = Now

        ' Anything read counts as the page answering again.
        If Len(Trim$(dueAmount)) > 0 Or Len(Trim$(dueDate)) > 0 _
           Or Len(Trim$(cancelDate)) > 0 Or Len(Trim$(policyStatus)) > 0 Then
            missed = 0
        End If

        If Len(Trim$(dueAmount)) = 0 And Len(Trim$(dueDate)) = 0 _
           And Len(Trim$(cancelDate)) = 0 And Len(Trim$(policyStatus)) = 0 Then
            ws.Cells(row, 8).value = Trim$("nothing found - left alone. " & note)
            blank = blank + 1
        Else
            names = Array("Web_pymnt_due", "updated_due_date", "updated_cancel_date", _
                          "Update_due_dates", "Last_Updated")
            values = Array(dueAmount, CrownDate(dueDate), CrownLiveCancel(policyStatus, CrownDate(cancelDate)), _
                           "Yes", Format$(Now, "mm-dd-yyyy hh:mm AM/PM"))

            ' The status is only sent when the page actually said one.
            ' An empty one would write over what the website holds, and a
            ' policy that quietly loses its status stops being called.
            If Len(policyStatus) > 0 Then
                names = CrownWith(names, "Status_")
                values = CrownWith(values, policyStatus)
            End If

            answer = CrownApiUpdate(CROWN_FORM_POLICY, CLng(recordId), names, values)

            If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
                ws.Cells(row, 8).value = Trim$("written. " & note)
                done = done + 1
            ElseIf Len(Trim$(answer)) = 0 Then
                ws.Cells(row, 8).value = "website did not answer - run again for this one"
            Else
                ws.Cells(row, 8).value = "refused: " & answer
            End If
        End If

        ' Long finished at Verve: cancelled more than 60 days ago, or
        ' nothing scheduled at all. Remembered so the next runs pass it by.
        If Len(cancelDate) > 0 Then
            If CrownUsDate(cancelDate) > 0 And CrownUsDate(cancelDate) < CDbl(Date) - CANCELLED_LONG_ENOUGH Then
                CrownVerveRemember policyNo, "Verve showed it cancelled on " & cancelDate
            End If
        ElseIf InStr(1, note, "nothing scheduled at Verve", vbTextCompare) > 0 Then
            CrownVerveRemember policyNo, "Verve showed nothing scheduled (Next Activity NONE, Future Premium $0.00)"
        ElseIf InStr(1, note, "Verve said: NONE", vbTextCompare) > 0 _
               And Val("0" & Trim$(dueAmount)) <= 0 And Len(futureAmount) = 0 Then
            ' Next Activity NONE, nothing owed (or a credit), nothing on
            ' the Future tab - finished, or paid in full. Nothing to chase.
            CrownVerveRemember policyNo, "nothing owed and nothing scheduled at Verve (Next Activity NONE)"
        ElseIf lookupAnswer = "notfound" Or lookupAnswer = "list" Then
            ' Remembered before 23 Nov without the other letters tried, those
            ' are looked up once more (above); this wording rests for a month.
            CrownVerveRemember policyNo, "Verve has no policy with this number (GAH, GAF and GAI all tried)"
        End If

        row = row + 1

NextVerve:
        If stopped Then Exit For
    Next i

    ' New terms of same-number renewals, as records of their own (8 Nov).
    madeCount = CrownMakeRenewals(renewals, ws, "Verve", 8, verveNotes)

    ws.Activate

    CrownPayBox policies.Count & " Trisura (Verve) policies on the website." & vbCrLf & _
           skipped & " cancelled more than " & CANCELLED_LONG_ENOUGH & " days ago and passed over." & vbCrLf & _
           badNumber & " had something in the policy number box that is not a policy number." & vbCrLf & _
           done & " written back to the website." & vbCrLf & _
           blank & " had nothing to read and were left as they were." & vbCrLf & _
           IIf(expiredSet > 0, expiredSet & " old term(s) set to Expired - the policy period on the website had ended and nothing is due at Verve." & vbCrLf, "") & _
           IIf(renewals.Count > 0, renewals.Count & " renewed at Verve under the same number, " & madeCount & " added as new records for the new term." & vbCrLf, "") & _
           IIf(rested > 0, rested & " passed over - Verve showed them long finished on an earlier run (they are looked at again after " & VERVE_REST_DAYS & " days)." & vbCrLf, "") & _
           IIf(quiet > 0, quiet & " have nothing scheduled at Verve (Next Activity NONE, " & _
               "Future Premium $0.00) - nothing owed, nothing to read." & vbCrLf, "") & _
           IIf(stopped, vbCrLf & "STOPPED EARLY: Verve stopped answering after " & _
               CONSECUTIVE_BEFORE_GIVING_UP & " policies in a row. Nothing was written from " & _
               "that point on. Run it again when the site is behaving." & vbCrLf, "") & vbCrLf & _
           IIf(wrongCount > 0, vbCrLf & wrongCount & " policy number(s) on the website have the wrong letters - read from Verve " & _
               "under the right number, please correct them on the website:" & wrongList & vbCrLf, "") & _
           reportNote & vbCrLf & vbCrLf & _
           IIf(dismissed > 0, "Verve's Session Expiring box was dismissed " & dismissed & _
               " times." & vbCrLf, "") & _
           IIf(signedBackIn > 0, "Verve signed the browser out " & signedBackIn & _
               " time(s) - it was signed back in and carried on." & vbCrLf, "") & _
           IIf(looked > 0, "The Future tab could not be read on " & looked & " policies. " & _
               "What those pages actually say is written on the VerveLook sheet - " & _
               "please send me that sheet." & vbCrLf & vbCrLf, "") & _
           "See the VervePayments sheet for the detail.", vbInformation, "Crown Superior"
End Sub

' One more on the end of an array, without caring how long it was.
Private Function CrownWith(ByVal list As Variant, ByVal extra As String) As Variant
    Dim out() As String
    Dim i As Long, n As Long

    n = UBound(list) - LBound(list) + 1
    ReDim out(0 To n)

    For i = 0 To n - 1
        out(i) = CStr(list(LBound(list) + i))
    Next i

    out(n) = extra
    CrownWith = out
End Function

' ---------------------------------------------------------------------
' 5. The Amount Due report - only for the statuses
' ---------------------------------------------------------------------
'
' Verve's policy page does not say whether a policy is in force; the
' Amount Due report does. This fetches it the way his own macro does,
' takes the two columns it needs, and leaves the file alone.
'
' His version deletes columns J:U, then F:H, then A:B, and works out what
' is left by counting. That is right until Verve adds a column. This one
' reads the heading row and looks for the words - and if the words are
' not there it says so and prints the heading row it did get, so the next
' run can be told exactly what to look for instead of guessing again.
'
' Nothing in here is allowed to stop the run. A missing report means the
' status falls back to what the billing line implies, which is what it
' was doing yesterday.

' The newest .csv put in Downloads since a moment we noted before asking
' for one.
'
' Chosen by when it arrived rather than by its name, so nothing depends on
' what the download was called - and yesterday's report can never answer
' for today's.
Private Function CrownNewestCsvSince(ByVal notBefore As Date) As String
    Dim fso As Object, folder As Object, file As Object
    Dim best As String
    Dim bestAt As Date

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(Environ$("USERPROFILE") & "\Downloads")
    On Error GoTo 0

    If folder Is Nothing Then Exit Function

    For Each file In folder.Files
        If LCase$(fso.GetExtensionName(file.Name)) = "csv" Then
            If file.DateLastModified >= notBefore And file.DateLastModified > bestAt Then
                bestAt = file.DateLastModified
                best = file.Path
            End If
        End If
    Next file

    CrownNewestCsvSince = best
End Function

' Two columns out of a csv, found by what their headings say.
'
' Opened for reading only: it is his download, in his Downloads folder,
' and nothing here has any business changing it.
'
' Each row is filed twice, under the policy number as written and under
' its digits alone, because no two systems here write a policy number the
' same way.
Private Function CrownCsvLookup(ByVal path As String, ByVal keyHeading As String, _
                                ByVal valueHeading As String, ByRef heading As String, _
                                ByRef found As Long) As Object
    Dim map As Object
    Dim parts() As String
    Dim fileNumber As Integer
    Dim line As String, key As String, digits As String, value As String
    Dim keyAt As Long, valueAt As Long
    Dim first As Boolean, byContent As Boolean

    Set map = CreateObject("Scripting.Dictionary")
    Set CrownCsvLookup = map
    heading = ""
    found = 0

    If Len(path) = 0 Then Exit Function

    keyAt = -1
    valueAt = -1
    first = True

    On Error GoTo Finished

    fileNumber = FreeFile
    Open path For Input As #fileNumber

    Do Until EOF(fileNumber)
        Line Input #fileNumber, line

        If Len(Trim$(line)) > 0 Then
            parts = CrownSplitCsvLine(line)

            If first Then
                heading = line
                keyAt = CrownColumnOf(parts, keyHeading, valueHeading)
                valueAt = CrownColumnOf(parts, valueHeading)
                first = False

                ' This report comes out of a report builder that names its
                ' columns textbox6, textbox25, textbox32 - so there is
                ' nothing to match a heading against. The columns are then
                ' found by what is IN them instead, further down.
                If keyAt < 0 Or valueAt < 0 Then
                    byContent = True

                    Exit Do
                End If
            ElseIf UBound(parts) >= keyAt And UBound(parts) >= valueAt Then
                key = UCase$(Trim$(parts(keyAt)))
                value = Trim$(parts(valueAt))

                If Len(key) > 0 And Len(value) > 0 Then
                    If Not map.Exists(key) Then
                        map.Add key, value
                        found = found + 1
                    End If

                    digits = CrownDigits(key)
                    If Len(digits) > 0 And Not map.Exists(digits) Then map.Add digits, value
                End If
            End If
        End If
    Loop

Finished:
    Close #fileNumber

    If byContent Then
        Set map = CrownCsvByContent(path, heading, found)
        Set CrownCsvLookup = map
    End If
End Function

' The same report, when its headings are no use.
'
' The policy column is the one whose values look like policy numbers -
' that is safe, because a policy number has a shape and nothing else in
' the report shares it.
'
' The status column is only accepted if every different value in it is a
' word this agency actually uses for a status. A column of unrecognised
' words is NOT taken as the status: writing a guess into the status field
' of a thousand policies is a far worse outcome than leaving them as they
' are, and the sheet says so rather than going quiet.
Private Function CrownCsvByContent(ByVal path As String, ByRef heading As String, _
                                   ByRef found As Long) As Object
    Dim map As Object
    Dim rows As Collection, parts As Variant
    Dim fileNumber As Integer
    Dim line As String, key As String, digits As String, value As String
    Dim i As Long, c As Long, widest As Long
    Dim policyAt As Long, statusAt As Long
    Dim hits() As Long, good() As Long, seen() As Long

    Set map = CreateObject("Scripting.Dictionary")
    Set CrownCsvByContent = map
    Set rows = New Collection
    found = 0

    If Len(path) = 0 Then Exit Function

    On Error GoTo Done

    fileNumber = FreeFile
    Open path For Input As #fileNumber

    Do Until EOF(fileNumber)
        Line Input #fileNumber, line

        If Len(Trim$(line)) > 0 Then
            parts = CrownSplitCsvLine(line)
            rows.Add parts

            If UBound(parts) > widest Then widest = UBound(parts)
        End If
    Loop

    Close #fileNumber

    If rows.Count < 2 Then Exit Function

    ReDim hits(0 To widest)
    ReDim good(0 To widest)
    ReDim seen(0 To widest)

    ' Row 1 is the heading row, whatever it says. Counted from row 2.
    For i = 2 To rows.Count
        parts = rows(i)

        For c = 0 To widest
            If UBound(parts) >= c Then
                value = Trim$(CStr(parts(c)))

                If Len(value) > 0 Then
                    seen(c) = seen(c) + 1

                    If CrownCouldBePolicyColumn(value) Then hits(c) = hits(c) + 1
                    If CrownIsStatusWord(value) Then good(c) = good(c) + 1
                End If
            End If
        Next c
    Next i

    policyAt = -1
    statusAt = -1

    For c = 0 To widest
        If seen(c) > 0 Then
            If hits(c) * 2 > seen(c) Then
                If policyAt < 0 Or hits(c) > hits(policyAt) Then policyAt = c
            End If

            ' Every value recognised, not merely most of them. A column
            ' that is right nine times in ten is a column that writes the
            ' wrong status onto one policy in ten.
            If good(c) = seen(c) Then
                If statusAt < 0 Or seen(c) > seen(statusAt) Then statusAt = c
            End If
        End If
    Next c

    If policyAt < 0 Or statusAt < 0 Then
        heading = heading & "  [columns found by content: policy " & policyAt & ", status " & statusAt & "]"

        Exit Function
    End If

    For i = 2 To rows.Count
        parts = rows(i)

        If UBound(parts) >= policyAt And UBound(parts) >= statusAt Then
            key = UCase$(Trim$(CStr(parts(policyAt))))
            value = Trim$(CStr(parts(statusAt)))

            If Len(key) > 0 And Len(value) > 0 Then
                If Not map.Exists(key) Then
                    map.Add key, value
                    found = found + 1
                End If

                digits = CrownDigits(key)
                If Len(digits) > 0 And Not map.Exists(digits) Then map.Add digits, value
            End If
        End If
    Next i

Done:
End Function

' The same shape test, but stricter, for working out which column is
' which.
'
' A date passes the ordinary test - 10/28/2026 is ten characters with
' eight digits in it - so a report that puts the date before the policy
' number would have its dates read as policy numbers. No carrier number
' in this book has a slash in it and every date does.
Private Function CrownCouldBePolicyColumn(ByVal text As String) As Boolean
    If InStr(text, "/") > 0 Then Exit Function

    CrownCouldBePolicyColumn = CrownLooksLikePolicy(text)
End Function

' 15 Dec: back to a signed-in Verve page with the quick policy lookup - sign in
' again in this window; if that does not do it, the first window (where the run
' signed in at the start) sent to its own Agency page.
Private Sub CrownVerveBackToLookup(ByVal drv As ChromeDriver, ByVal By As Selenium.By, ByVal Keys As Selenium.Keys, ByVal wsInput As Worksheet)
    On Error Resume Next
    drv.Get wsInput.Range("URL_9").value
    If CrownWaitFor(drv, By, "ID", "LoginControl_LoginNameTextBox", 20) Then
        EnterData drv, Keys, "LoginControl_LoginNameTextBox", wsInput.Range("USER_2").value, "ID", "", True
        EnterData drv, Keys, "LoginControl_PasswordTextBox", wsInput.Range("PASS_2").value, "ID", "", True
        ClickElement drv, "LoginControl_LoginLinkButton", "ID"
    End If
    If CrownWaitFor(drv, By, "ID", VERVE_LOOKUP_BOX, 40) Then Exit Sub

    drv.SwitchToPreviousWindow
    drv.ExecuteScript "location.href=location.href.replace(/controlloader\.aspx.*$/i,'controlloader.aspx?p=Agency');"
    Err.Clear
End Sub

' What page Verve is on, for the message when the lookup is missing.
Private Function CrownVervePageName(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVervePageName = Left$(CStr(drv.ExecuteScript("return (document.title||'')+' - '+location.pathname+' - '+((document.body&&document.body.innerText)||'').replace(/\s+/g,' ').slice(0,120);")), 220)
    If Len(CrownVervePageName) = 0 Then CrownVervePageName = "page could not be read"
End Function

' A transaction, not a status ("Reinstatement", "New Business" ...).
Private Function CrownIsTransactionWord(ByVal text As String) As Boolean
    Dim m As Object

    Set m = CreateObject("VBScript.RegExp")
    m.IgnoreCase = True
    m.Pattern = "^\s*(reinstatement|new business|renewal|endorsement|rewrite|re-?write|policy change)\b"
    CrownIsTransactionWord = m.Test(text)
End Function

' The cancellation date ("09/03/2026") when the Billing statement's last
' lines are a cancellation with no reinstatement or payment after it;
' "" otherwise. Goes to the last page of the statement first (it is in
' pages of 25, oldest first).
Private Function CrownVerveStatementCancel(ByVal drv As ChromeDriver) As String
    Dim answer As String, tries As Long

    For tries = 1 To 4
        On Error Resume Next
        answer = CStr(drv.ExecuteScript(CrownVerveStatementJs()))
        If Err.Number <> 0 Then answer = ""
        On Error GoTo 0

        If answer <> "paging" Then Exit For

        drv.Wait 2500
        WaitForPopupToDisappear drv, 10000
    Next tries

    If Left$(answer, 10) = "cancelled|" Then CrownVerveStatementCancel = CrownFirstDate(Mid$(answer, 11))
End Function

Private Function CrownVerveStatementJs() As String
    CrownVerveStatementJs = _
        "var cl=function(e){return (e.innerText||'').replace(/\s+/g,' ').trim();};" & _
        "var hdr=null,grid=null;[].slice.call(document.querySelectorAll('tr')).forEach(function(tr){" & _
        "var c=[].slice.call(tr.children).map(cl);if(!hdr&&c.indexOf('Description')>=0&&c.indexOf('Billed')>=0&&c.indexOf('Paid')>=0){hdr=c;grid=tr.closest('table');}});" & _
        "if(!grid)return 'nogrid';" & _
        "var outer=grid.parentNode;for(var u=0;u<6&&outer&&!/Page \d+ of \d+/.test(cl(outer));u++)outer=outer.parentNode;" & _
        "var pg=outer?cl(outer).match(/Page (\d+) of (\d+)/):null;" & _
        "if(pg&&+pg[1]<+pg[2]){var ls=[].slice.call(outer.querySelectorAll('a,span,td')).filter(function(a){return cl(a)===pg[2]&&a.children.length===0;});" & _
        "if(ls.length){ls[ls.length-1].click();return 'paging';}return 'nopage';}" & _
        "var di=hdr.indexOf('Description'),pi=hdr.indexOf('Paid');var rows=[];" & _
        "[].slice.call(grid.querySelectorAll('tr')).forEach(function(tr){var c=[].slice.call(tr.children).map(cl);" & _
        "if(c.length>=hdr.length-1&&c[di]&&c[di]!=='Description')rows.push({d:c[di],p:c[pi]||''});});" & _
        "var cx=-1,after=-1,eff='';rows.forEach(function(r,k){" & _
        "if(/cancellation (premium|credit) eff|final cancellation notice/i.test(r.d)){cx=k;var m=r.d.match(/eff\.?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i);if(m)eff=m[1];}" & _
        "else if(/reinstat/i.test(r.d)||(parseFloat(r.p.replace(/[^0-9.\-]/g,''))||0)!==0)after=k;});" & _
        "return (cx>=0&&cx>after&&eff)?'cancelled|'+eff:'no';"
End Function

' Is this one of the words this agency uses for a policy's status?
'
' A fixed list on purpose. Anything outside it means the column is not the
' status column, and the statuses are left alone.
Private Function CrownIsStatusWord(ByVal text As String) As Boolean
    Dim word As String
    Dim known As Variant
    Dim i As Long

    word = LCase$(Trim$(text))

    known = Array("active", "cancelled", "canceled", "cancel", "cancel notice", _
                  "cx notice", "pending", "pending cancellation", "expired", "lapsed", _
                  "reinstated", "non-renewed", "nonrenewed", "non renewal", "in force", _
                  "inforce", "new", "renewed", "rewritten")

    For i = LBound(known) To UBound(known)
        If word = known(i) Then
            CrownIsStatusWord = True

            Exit Function
        End If
    Next i
End Function

Private Function CrownVerveStatuses(ByVal drv As ChromeDriver, ByVal By As Selenium.By, _
                                    ByVal Keys As Selenium.Keys, ByVal wsInput As Worksheet, _
                                    ByRef note As String) As Object
    Dim map As Object
    Dim asked As Date
    Dim path As String, heading As String
    Dim tries As Long, found As Long

    Set map = CreateObject("Scripting.Dictionary")
    Set CrownVerveStatuses = map
    note = "no statuses from the report - each one is as the billing line reads it"

    On Error Resume Next

    If Not CrownWaitFor(drv, By, "ID", VERVE_TOOLS_MENU, 30) Then
        note = "Agency Tools never appeared - statuses are as the billing line reads them"
        GoTo BackToTheSite
    End If

    ClickElement drv, VERVE_TOOLS_MENU, "ID"
    drv.Wait 2000
    ClickElement drv, VERVE_REPORTS_LINK, "XPATH"
    drv.Wait 2000
    drv.ExecuteScript "window.scrollTo(0, 168);"

    If Not CrownWaitFor(drv, By, "ID", VERVE_AMOUNT_DUE, 30) Then
        note = "the Amount Due report was not on the reports list - statuses are as the billing line reads them"
        GoTo BackToTheSite
    End If

    ClickElement drv, VERVE_AMOUNT_DUE, "ID"
    drv.Wait 2000

    If Not CrownWaitFor(drv, By, "ID", VERVE_RPT_ACTIVE, 30) Then
        note = "the report would not open - statuses are as the billing line reads them"
        GoTo BackToTheSite
    End If

    SelectOption drv, VERVE_RPT_ACTIVE, "option", "ID", "Yes"

    ' Six months back, the same window his own macro asks for.
    EnterData drv, Keys, "//input[@id='" & VERVE_RPT_START & "']", _
              Format$(DateAdd("m", -6, Date), "mm/dd/yyyy"), "XPATH", True, True

    If CrownWaitFor(drv, By, "ID", VERVE_RPT_COMPANY, 30) Then
        SelectOption drv, VERVE_RPT_COMPANY, "option", "ID", "Trisura Insurance Company"
        drv.Wait 1000
    End If

    ClickElement drv, VERVE_RPT_DETAIL, "ID"
    ClickElement drv, VERVE_RPT_RUN, "ID"

    If Not CrownWaitFor(drv, By, "ID", VERVE_RPT_EXPORT, 90) Then
        note = "the report did not finish running - statuses are as the billing line reads them"
        GoTo BackToTheSite
    End If

    ' Noted before asking, so only a file that arrives after this counts.
    asked = Now

    ClickElement drv, VERVE_RPT_EXPORT, "ID"
    drv.Wait 1000
    drv.FindElementByLinkText("CSV (comma delimited)").Click

    For tries = 1 To 60
        path = CrownNewestCsvSince(asked)
        If Len(path) > 0 Then Exit For
        drv.Wait 500
        DoEvents
    Next tries

    If Len(path) = 0 Then
        note = "the report never arrived in Downloads - statuses are as the billing line reads them"
        GoTo BackToTheSite
    End If

    Set map = CrownCsvLookup(path, "polic", "status", heading, found)
    Set CrownVerveStatuses = map

    If found = 0 And InStr(1, path, "DailyTransactions", vbTextCompare) > 0 Then
        ' What arrives is Policy Daily Transactions: one line per
        ' cancellation, reinstatement, renewal or new policy - not a status
        ' per policy. Reading "Reinstatement" as a status would be a guess.
        note = "The Verve report is Policy Daily Transactions - it lists cancellations, " & _
               "reinstatements and renewals, not each policy's status - so each status " & _
               "is as that policy's own billing line reads it."
    ElseIf found = 0 Then
        note = "the report came down but no column in it could be read as a policy number" & vbCrLf & _
               "with a status beside it. Nothing was written to any policy's status." & vbCrLf & _
               "Its heading row was: " & Left$(heading, 240)
    Else
        note = found & " statuses read from the Amount Due report."
    End If

BackToTheSite:
    ' Back to a signed-in page. The report has taken the window somewhere
    ' the quick policy lookup does not exist.
    drv.ExecuteScript "window.open(arguments[0])", wsInput.Range("URL_9").value
    drv.SwitchToNextWindow

    If CrownWaitFor(drv, By, "ID", "LoginControl_LoginNameTextBox", 20) Then
        EnterData drv, Keys, "LoginControl_LoginNameTextBox", wsInput.Range("USER_2").value, "ID", "", True
        EnterData drv, Keys, "LoginControl_PasswordTextBox", wsInput.Range("PASS_2").value, "ID", "", True
        ClickElement drv, "LoginControl_LoginLinkButton", "ID"
    End If

    Err.Clear
End Function
