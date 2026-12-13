Attribute VB_Name = "CrownRunner"
Option Explicit

' =====================================================================
' Crown Superior - quoting the queue without being asked each time
' ---------------------------------------------------------------------
' Leave the tool open and run this. It asks the website what is waiting,
' quotes each one through United and then Verve the way you already do,
' sends each answer back, and writes down what happened to every single
' one - a RunLog line per carrier. The Verve leg is CrownVerveQuote.
'
' It does NOT decide on its own that it is allowed. The switch lives on
' the website - Get a quote, Customer Quotes, "Rating quotes through the
' carriers" - so you can turn it off from your phone and this will stop
' at the next quote rather than finishing the batch.
'
' WHERE THE FIGURES COME FROM
'
' FillandScrapeUaigQuotePayment writes a row onto the QuotePay sheet:
'
'     F  UAIG          L  first due date
'     G  first name    M  down payment
'     H  last name     N  installment
'     I  e-mail
'     J  phone
'
' So this notes how far down QuotePay has got BEFORE quoting, and reads
' the row that appears afterwards. No new row means the quote did not
' finish - and then nothing is sent, because a quote that did not happen
' must not reach a customer as one that did.
'
' WHAT IT WILL STILL STOP FOR
'
' Alerts it knows are harmless are waved through by CrownUnblock. Alerts
' it does not know are written down and that one quote is abandoned -
' unattended, there is nobody to ask.
'
' The message boxes inside his United and Verve macros (Complete, the
' retry questions, the employer-name prompts, "Could not find payment
' plan details", "Please fix the error") are skipped while this runs and
' the reason goes on the RunLog line instead.
' =====================================================================

' Set while a batch is running. CrownUnblock reads it and stops asking
' questions nobody is there to answer.
Public CrownUnattended As Boolean

' Set while CrownAutoQuoting's timer is the one running this. No boxes at
' all then - a box at 3am waits for a morning that has not come, and the
' timer behind it stops too. What would have been said goes on RunLog.
Public CrownAutoMode As Boolean

' How many in a row may fail before it gives up on the batch. A single
' bad quote is a bad quote; four in a row is something wrong with the
' carrier's site or with the sign-in, and grinding through fifty more
' helps nobody.
Private Const RUN_STOP_AFTER As Long = 4

' Most quotes in one go, so an overnight run cannot surprise anybody.
Private Const RUN_MOST As Long = 25


Public Sub CrownRunQuotes()
    Dim json As String
    Dim ids As Collection, names As Collection
    Dim rateNow As Boolean
    Dim i As Long, did As Long, failed As Long, inARow As Long
    Dim who As String, note As String, answer As String
    Dim carrier As String, down As String, monthly As String, term As String
    Dim ws As Worksheet, row As Long
    Dim before As Long, after As Long
    Dim stopped As Long
    Dim loaded As Boolean
    Dim vDid As Long, vFailed As Long
    Dim carriers As Collection
    Dim doUnited As Boolean, doVerve As Boolean
    Dim leftAlone As Boolean, stopWhy As String
    Dim priced As Boolean, vNote As String, gaveUp As Long
    Dim uNoPrice As Boolean, uNote As String
    Dim uDue As String

    json = CrownQuoteWork(RUN_MOST)

    If Len(Trim$(json)) = 0 Then
        If CrownAutoMode Then
            CrownAutoNote "the website did not answer - will try again next time"
        Else
            MsgBox "The website did not answer, so nothing has been done.", _
                   vbExclamation, "Crown Superior"
        End If

        Exit Sub
    End If

    rateNow = (InStr(1, json, """rate_now"":true", vbTextCompare) > 0)

    ' Outside the hours, or switched off: the timer simply asks again in a
    ' while. Nothing to say - it would be the same line every 15 minutes.
    If Not rateNow And CrownAutoMode Then Exit Sub

    If Not rateNow Then
        ' Two different reasons with two different fixes: the switch is
        ' off, or the switch is on and it is the wrong time of day. One
        ' message for both sends him looking at the wrong thing. The
        ' website decides both and says which.
        If InStr(1, json, """rate_on"":true", vbTextCompare) > 0 Then
            MsgBox "Rating is switched on, but the website only sends quotes out " & _
                   "to the carriers " & CrownJsonText(json, 1, "rate_hours") & _
                   ", and it makes the time " & CrownJsonText(json, 1, "rate_hour") & _
                   ":00 right now." & vbCrLf & vbCrLf & _
                   "Nothing has been quoted. To change the hours: Get a quote, " & _
                   "Customer Quotes, ""Only rate between"".", _
                   vbInformation, "Crown Superior"
        Else
            MsgBox "Rating through the carriers is switched OFF on the website, " & _
                   "so nothing has been quoted." & vbCrLf & vbCrLf & _
                   "To turn it on: Get a quote, Customer Quotes, " & _
                   """Rating quotes through the carriers"".", _
                   vbInformation, "Crown Superior"
        End If

        Exit Sub
    End If

    Set ids = New Collection
    Set names = New Collection
    Set carriers = New Collection
    CrownReadWorkList json, ids, names, carriers

    If ids.Count = 0 Then
        If Not CrownAutoMode Then MsgBox "Nothing is waiting to be quoted.", vbInformation, "Crown Superior"

        Exit Sub
    End If

    If Not CrownAutoMode Then
    If MsgBox(ids.Count & " quote(s) waiting." & vbCrLf & vbCrLf & _
              "This will quote each one through United and send the answer " & _
              "back to the website. You can leave it running." & vbCrLf & vbCrLf & _
              "Carry on?", vbYesNo + vbQuestion, "Crown Superior") <> vbYes Then
        Exit Sub
    End If
    End If

    ' By hand, RunLog starts clean. On the timer it is added to, so a
    ' night's worth of runs can be read in the morning.
    Set ws = CrownRunSheet(CrownAutoMode)
    row = ws.Cells(ws.Rows.Count, 1).End(xlUp).row + 1
    If row < 2 Then row = 2

    CrownUnattended = True

    ' Bring the new quotes into the workbook first.
    '
    ' The runner asks the website what is waiting and then looks each one
    ' up in the workbook. A quote that has come in since the last fetch is
    ' not there yet, and the run logs "could not find that quote in the
    ' tool" for every single one - which is what happened to Eltiana
    ' Jones. Remembering to press another button first is not something an
    ' unattended runner should need.
    '
    ' Quietly, because a message box would stop the run until somebody
    ' pressed OK. Whatever it says goes on the RunLog instead.
    ws.Cells(row, 1).value = Now
    ws.Cells(row, 6).value = "bringing new quotes in: " & _
        Replace(Replace(CrownFetchReport(), vbCrLf, " "), vbLf, " ")
    row = row + 1

    On Error GoTo Finished

    For i = 1 To ids.Count
        who = CStr(names(i))
        note = ""
        CrownUnitedPicked = ""   ' 13 Dec: United symbol picks for this customer only
        carrier = "United Auto"
        down = ""
        uDue = ""
        monthly = ""
        term = ""

        ws.Cells(row, 1).value = Now
        ws.Cells(row, 2).value = ids(i)
        ws.Cells(row, 3).value = who

        ' The tick boxes on the website card: both unless he unticked one.
        doUnited = (InStr(1, CStr(carriers(i)), "united", vbTextCompare) > 0)
        doVerve = (InStr(1, CStr(carriers(i)), "verve", vbTextCompare) > 0)
        priced = False
        vNote = ""
        CrownLastStopReason = ""
        CrownLastStopState = ""
        CrownLastAlert = ""

        ' The request as it is on the website NOW - corrections made there
        ' since it was first brought in are used (24 Oct).
        On Error Resume Next
        CrownRefreshQuoteById CLng(ids(i))
        Err.Clear
        On Error GoTo Finished

        loaded = CrownLoadQuoteById(CLng(ids(i)), who)

        ' 20 Nov: drivers 2-4 checked against the website (driver 3 went missing).
        If loaded Then
            On Error Resume Next
            CrownSyncDriversFromSite CLng(ids(i))
            Err.Clear
            On Error GoTo Finished
        End If

        leftAlone = False

        If Not loaded Then
            note = "could not find that quote in the tool - run CrownFetchNewQuotes first"
        ElseIf Not doUnited Then
            note = "United unticked on the website - Verve only"
        ElseIf Not CrownQuoteStillWanted(CLng(ids(i)), "united", stopWhy) Then
            ' 13 Nov: left to staff (or United unticked) after the list was taken.
            note = "United not started - " & stopWhy
            doUnited = False
            If InStr(1, stopWhy, "left to staff", vbTextCompare) > 0 Then leftAlone = True
        Else
            ' 12 Nov: room made before counting, so a move never reads as "no row written".
            CrownQuotePayMakeRoom
            before = CrownQuotePayRows()

            ' One customer's "not today" must never be read as the next one's.
            CrownLastStopReason = ""
            CrownLastStopState = ""
            CrownLastAlert = ""

            ' Nor one customer's second United price the next one's.
            CrownUnitedCover = Empty   ' 22 Nov: one customer's coverage never sent with the next one's price
            CrownUnitedDirectDown = ""
            CrownUnitedDirectMonthly = ""
            CrownUnitedDirectFirstDue = ""
            CrownUnitedAutoDown = ""
            CrownUnitedAutoMonthly = ""
            CrownUnitedAutoFirstDue = ""
            CrownUnitedPagePlan = ""
            CrownUnitedAuto30Down = "": CrownUnitedAuto30Monthly = "": CrownUnitedAuto30FirstDue = ""
            CrownUnitedDirect30Down = "": CrownUnitedDirect30Monthly = "": CrownUnitedDirect30FirstDue = ""
            CrownUnited30Heading = ""

            ' His own quoting, exactly as he runs it by hand.
            On Error Resume Next
            Err.Clear
            FillandScrapeUaigQuotePayment
            If Err.Number <> 0 Then note = "the quoting stopped: " & Err.Description
            Err.Clear
            On Error GoTo Finished

            after = CrownQuotePayRows()

            If after > before Then
                CrownReadQuotePayRow after, down, monthly, term, uDue
            ElseIf Len(CrownLastStopReason) > 0 Then
                ' United said no for a reason of its own - the weather notice.
                ' His words: "I would expect this msg to be transposed back to
                ' the quote". So it goes to the website as this quote's note,
                ' marked as being worked on rather than refused, because it is
                ' United saying not today, not the customer being turned down.
                Dim told As String

                told = CrownQuoteResult(CLng(ids(i)), _
                    Array("carrier", "state", "note", "who"), _
                    Array(carrier, IIf(CrownLastStopState = "declined", "declined", "working"), CrownLastStopReason, "the quoting tool"))

                If InStr(1, told, """ok"":true", vbTextCompare) > 0 Then
                    note = "United would not quote - sent to the website: " & CrownLastStopReason
                Else
                    note = "United would not quote (" & CrownLastStopReason & _
                           ") and the website refused the note: " & Left$(told, 80)
                End If

                stopped = stopped + 1
            ElseIf Len(note) = 0 Then
                ' Nothing was written, so nothing was quoted. Said plainly
                ' rather than sending a blank quote to a customer.
                note = "no payment plan came back - nothing sent"

                If Len(CrownLastAlert) > 0 Then
                    note = note & " (why: " & Left$(CrownLastAlert, 120) & ")"
                End If
            End If
        End If

        ' 31 Oct: which plan the QuotePay figures are. United's page opens as
        ' direct bill, so normally they are the direct bill price and the auto
        ' pay one comes from CrownUnitedDirectBill.
        Dim pPlan As String, pDown As String, pMonthly As String, pDue As String, extraDirect As Boolean

        pPlan = "autopay": pDown = down: pMonthly = monthly: pDue = uDue: extraDirect = True

        If Len(CrownUnitedAutoMonthly) > 0 And CrownUnitedPagePlan = "direct" Then
            pDown = CrownUnitedAutoDown: pMonthly = CrownUnitedAutoMonthly
            If Len(CrownUnitedAutoFirstDue) > 0 Then pDue = CrownUnitedAutoFirstDue
        ElseIf CrownUnitedPagePlan = "direct" Then
            ' Only the direct bill price came back: sent as what it is.
            pPlan = "direct": extraDirect = False
        End If

        ' 19 Nov (Tony, LaSunya Cooks #12600: "i clicked to leave quote to me.
        ' it still quoted"): United was already running when it was left to
        ' staff. Its price is not put on the card - the request is theirs now.
        If (Len(down) > 0 Or Len(monthly) > 0) And Not leftAlone Then
            If Not CrownQuoteStillWanted(CLng(ids(i)), "united", stopWhy) Then
                If InStr(1, stopWhy, "left to staff", vbTextCompare) > 0 Then
                    leftAlone = True
                    note = Trim$(note & " United finished after the request was left to staff - its price was NOT put on the website")
                    down = "": monthly = ""
                End If
            End If
        End If

        If Len(down) > 0 Or Len(monthly) > 0 Then
            answer = CrownQuoteResult(CLng(ids(i)), _
                CrownWithCover(Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due"), Empty, True), _
                CrownWithCover(Empty, Array(carrier, "quoted", pDown, pMonthly, term, "the quoting tool", pPlan, pDue), False))

            If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
                did = did + 1
                inARow = 0
                priced = True
                CrownLogQuoteHistory carrier & IIf(pPlan = "direct", " (direct bill)", ""), pDown, pMonthly, term

                ' And the direct bill (no auto pay) quote, when United gave one.
                If extraDirect And (Len(CrownUnitedDirectDown) > 0 Or Len(CrownUnitedDirectMonthly) > 0) Then
                    If InStr(1, CrownQuoteResult(CLng(ids(i)), _
                            CrownWithCover(Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due"), Empty, True), _
                            CrownWithCover(Empty, Array(carrier, "quoted", CrownUnitedDirectDown, CrownUnitedDirectMonthly, term, "the quoting tool", "direct", _
                                  IIf(Len(CrownUnitedDirectFirstDue) > 0, CrownUnitedDirectFirstDue, uDue)), False)), _
                            """ok"":true", vbTextCompare) > 0 Then
                        note = Trim$(note & " / direct bill: down " & CrownUnitedDirectDown & ", monthly " & CrownUnitedDirectMonthly)
                        CrownLogQuoteHistory carrier & " (direct bill)", CrownUnitedDirectDown, CrownUnitedDirectMonthly, term
                    End If
                End If
                ' 24 Nov: the 30-day plan (card row "30-day plan", staff only).
                If Len(CrownUnitedAuto30Monthly) > 0 Then
                    CrownQuoteResult CLng(ids(i)), Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due", "note"), _
                        Array(carrier, "quoted", CrownUnitedAuto30Down, CrownUnitedAuto30Monthly, term, "the quoting tool", "autopay2", _
                              CrownUnitedAuto30FirstDue, CrownUnited30Heading & " (30 days)")
                    note = Trim$(note & " / auto pay 30 days: down " & CrownUnitedAuto30Down)
                End If
                If Len(CrownUnitedDirect30Monthly) > 0 Then
                    CrownQuoteResult CLng(ids(i)), Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due", "note"), _
                        Array(carrier, "quoted", CrownUnitedDirect30Down, CrownUnitedDirect30Monthly, term, "the quoting tool", "direct2", _
                              CrownUnitedDirect30FirstDue, CrownUnited30Heading & " (30 days)")
                    note = Trim$(note & " / direct bill 30 days: down " & CrownUnitedDirect30Down)
                End If

                note = Trim$(note & " sent" & IIf(pPlan = "direct", " (direct bill only)", "") & ": down " & pDown & ", monthly " & pMonthly)
            Else
                failed = failed + 1
                inARow = inARow + 1
                note = Trim$(note & " the website refused it: " & Left$(answer, 90))
            End If
        ElseIf Len(CrownLastStopReason) = 0 And doUnited And Not leftAlone Then
            failed = failed + 1
            inARow = inARow + 1
        End If

        ws.Cells(row, 4).value = down
        ws.Cells(row, 5).value = monthly
        ws.Cells(row, 6).value = note
        row = row + 1

        ' 29 Oct (Tony: "why didn't it relate any message regarding the
        ' united quote"): United tried and gave nothing, without saying no.
        uNoPrice = doUnited And loaded And Len(down) = 0 And Len(monthly) = 0 _
                   And Len(CrownLastStopReason) = 0
        uNote = note

        ' Then Verve for the same customer - whatever United did. If United
        ' would not quote (the weather notice) this is the price they get.
        If loaded And doVerve And Not leftAlone Then
            If Not CrownQuoteStillWanted(CLng(ids(i)), "verve", stopWhy) Then
                doVerve = False
                If InStr(1, stopWhy, "left to staff", vbTextCompare) > 0 Then leftAlone = True
                ws.Cells(row, 1).value = Now
                ws.Cells(row, 2).value = ids(i)
                ws.Cells(row, 3).value = who
                ws.Cells(row, 6).value = "Verve not started - " & stopWhy
                row = row + 1
            End If
        End If

        If loaded And doVerve And Not leftAlone Then
            If CrownRunVerve(ws, row, CLng(ids(i)), who) Then
                vDid = vDid + 1
                inARow = 0
                priced = True
            Else
                vFailed = vFailed + 1
                vNote = CStr(ws.Cells(row, 6).value)
            End If

            row = row + 1
        End If

        ' 13 Dec (Tony): United left a VIN symbol blank and the tool picked the
        ' first one - the card says so, to check the VIN / vehicle against it.
        If Len(CrownUnitedPicked) > 0 Then
            On Error Resume Next
            CrownQuoteCheck CLng(ids(i)), "United", "United left the VIN symbol blank and the tool picked the first one - " & CrownUnitedPicked & ". Check the VIN / vehicle on the United quote."
            Err.Clear
            On Error GoTo Finished
        End If

        ' One company priced, the other did not: the card on the website says
        ' which was tried and why. (Nothing priced is handled just below.)
        If priced Then
            On Error Resume Next
            If uNoPrice Then CrownQuoteNote CLng(ids(i)), "United", uNote
            If doVerve And Len(vNote) > 0 Then CrownQuoteNote CLng(ids(i)), "Verve", vNote
            Err.Clear
            On Error GoTo Finished
        End If

        ' Nothing reached the website for this customer. Left alone it
        ' stays on the waiting list and is tried again in five minutes,
        ' and again, for ever - United and Verve see the same customer
        ' over and over. So the website is told; after two tries it takes
        ' the request off the list and shows it as "left to you" with
        ' this reason. (United's weather notice is not a failure - that
        ' already went to the website as the quote's note.)
        If Not priced And Len(CrownLastStopReason) = 0 And Not leftAlone Then
            Dim why As String, told2 As String

            why = ""
            If doUnited Then why = "United: " & Left$(note, 280)
            If doVerve And Len(vNote) > 0 Then
                why = why & IIf(Len(why) > 0, " / ", "") & Left$(vNote, 300)
            End If
            If Not loaded Then why = "could not find that quote in the tool"

            told2 = CrownQuoteFail(CLng(ids(i)), why)

            If InStr(1, told2, """skipped"":true", vbTextCompare) > 0 Then
                gaveUp = gaveUp + 1
                ws.Cells(row, 1).value = Now
                ws.Cells(row, 2).value = ids(i)
                ws.Cells(row, 3).value = who
                ws.Cells(row, 6).value = "tried twice with no price - taken off the list, " & _
                                         "shown as Left to you on the website"
                row = row + 1
            End If
        End If

        DoEvents

        If inARow >= RUN_STOP_AFTER Then
            ws.Cells(row, 6).value = "stopped - " & inARow & " in a row came back with nothing"
            row = row + 1

            Exit For
        End If
    Next i

Finished:
    CrownUnattended = False

    If CrownAutoMode Then Exit Sub

    On Error Resume Next
    ws.Activate
    On Error GoTo 0

    MsgBox ids.Count & " quote(s) were waiting." & vbCrLf & _
           did & " quoted with United and sent to the website." & vbCrLf & _
           vDid & " quoted with Verve and sent to the website." & vbCrLf & _
           IIf(vFailed > 0, vFailed & " got no Verve price - the RunLog says why." & vbCrLf, "") & _
           IIf(stopped > 0, stopped & " United would not quote today - its reason was sent " & _
               "to the website." & vbCrLf, "") & _
           failed & " came back with nothing and were left for you." & vbCrLf & _
           IIf(gaveUp > 0, gaveUp & " had now failed twice and were taken off the list - " & _
               "on the website they show as Left to you." & vbCrLf, "") & vbCrLf & _
           IIf(inARow >= RUN_STOP_AFTER, _
               "It stopped early because " & inARow & " in a row came back with nothing - " & _
               "worth checking you are still signed in to United." & vbCrLf & vbCrLf, "") & _
           "The RunLog sheet has a line for every one.", _
           vbInformation, "Crown Superior"
End Sub


' 12 Nov (Tony: "can quote pay sheet not have this limitation?"): when
' QuotePay reaches row 29 its rows (F:N, from row 5) are added to the
' bottom of a "QuotePay History" sheet - made the first time, with the
' date and time they were moved in column A - and cleared off QuotePay,
' which starts again at row 5. Nothing is deleted. True when there is room.
Public Function CrownQuotePayMakeRoom() As Boolean
    Dim ws As Worksheet, hist As Worksheet
    Dim last As Long, hLast As Long, n As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("QuotePay")
    Set hist = ThisWorkbook.Sheets("QuotePay History")
    On Error GoTo 0

    If ws Is Nothing Then Exit Function
    If Application.WorksheetFunction.CountA(ws.Range("F29:K29")) = 0 Then
        CrownQuotePayMakeRoom = True
        Exit Function
    End If

    last = ws.Cells(ws.Rows.Count, "F").End(xlUp).row
    If last < 5 Then last = 30

    On Error GoTo Failed

    If hist Is Nothing Then
        Set hist = ThisWorkbook.Sheets.Add(After:=ws)
        hist.Name = "QuotePay History"
        hist.Range("A1").value = "Moved"
        hist.Range("B1:J1").value = ws.Range("F4:N4").value
        hist.Rows(1).Font.Bold = True
    End If

    hLast = hist.Cells(hist.Rows.Count, "B").End(xlUp).row
    If hLast < 1 Then hLast = 1
    n = last - 4

    hist.Range("B" & hLast + 1).Resize(n, 9).value = ws.Range("F5:N" & last).value
    hist.Range("A" & hLast + 1).Resize(n, 1).value = Format$(Now, "mm/dd/yyyy hh:nn AM/PM")
    hist.Range("H" & hLast + 1).Resize(n, 1).NumberFormat = "mm/dd/yyyy"   ' L, First Due Date

    ws.Range("F5:N" & last).ClearContents

    CrownQuotePayMakeRoom = True
    Exit Function

Failed:
    CrownLastAlert = "QuotePay rows could not be moved to QuotePay History: " & Err.Description
End Function


' How far down the QuotePay sheet has got.
'
' Column F is the one his own writer counts from, so it is the one
' counted here - a different column would disagree the moment a row is
' written with some cells blank.
Private Function CrownQuotePayRows() As Long
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("QuotePay")
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    CrownQuotePayRows = ws.Cells(ws.Rows.Count, "F").End(xlUp).row
End Function


' The figures off one QuotePay row.
'
' Term comes from the pay plan his scraper picks - the 16.67% down column,
' which is the six pay. It is written out rather than worked out from the
' instalment, because a number derived from another number is a number
' that can be wrong in a new way.
Private Sub CrownReadQuotePayRow(ByVal row As Long, ByRef down As String, _
                                 ByRef monthly As String, ByRef term As String, _
                                 Optional ByRef firstDue As String)
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("QuotePay")
    On Error GoTo 0

    If ws Is Nothing Or row < 2 Then Exit Sub

    down = CrownPlainMoney(ws.Cells(row, "M").value)
    monthly = CrownPlainMoney(ws.Cells(row, "N").value)
    ' 29 Oct: L is United's First Due Date for the plan.
    firstDue = Trim$(ws.Cells(row, "L").Text)

    If Len(down) > 0 Or Len(monthly) > 0 Then term = "6 months"
End Sub


' An amount with the dollar sign and the commas off, or nothing at all.
Private Function CrownPlainMoney(ByVal value As Variant) As String
    Dim text As String
    Dim i As Long, ch As String, out As String

    text = Trim$(CStr(value))
    If Len(text) = 0 Then Exit Function

    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)

        If (ch >= "0" And ch <= "9") Or ch = "." Then
            out = out & ch
        ElseIf ch = "-" And Len(out) = 0 Then
            out = "-"
        End If
    Next i

    If Not IsNumeric(out) Then Exit Function

    CrownPlainMoney = out
End Function


' The request numbers and names out of what the website sent.
'
' Read by hand rather than with a JSON reader, because VBA has none and
' this answer has a known shape: every item carries "id": followed by a
' number, and "name": followed by text. Anything it cannot read is
' skipped rather than guessed at.
Public Sub CrownReadWorkList(ByVal json As String, ByRef ids As Collection, _
                             ByRef names As Collection, _
                             Optional ByVal carriers As Collection)
    Dim at As Long, stop_ As Long
    Dim number As String, who As String
    Dim which As String

    at = InStr(1, json, """items""", vbTextCompare)
    If at = 0 Then Exit Sub

    Do
        at = InStr(at + 1, json, """id"":", vbTextCompare)
        If at = 0 Then Exit Do

        number = ""
        stop_ = at + 5

        Do While stop_ <= Len(json)
            If Mid$(json, stop_, 1) >= "0" And Mid$(json, stop_, 1) <= "9" Then
                number = number & Mid$(json, stop_, 1)
                stop_ = stop_ + 1
            Else
                Exit Do
            End If
        Loop

        If Len(number) = 0 Then Exit Do

        who = CrownJsonText(json, at, "name")

        ids.Add CLng(number)
        names.Add IIf(Len(who) = 0, "request " & number, who)

        ' Which carriers he left ticked for this one. Read up to the next
        ' item only, so one customer's choice is never read as the next's.
        ' Missing means an older website: both, as before.
        If Not carriers Is Nothing Then
            which = CrownJsonText(Left$(json, CrownItemEnd(json, at)), at, "carriers")
            carriers.Add IIf(Len(which) = 0, "united,verve", which)
        End If
    Loop
End Sub


' Where the item that starts at "at" ends: the next "id": or the end.
Private Function CrownItemEnd(ByVal json As String, ByVal at As Long) As Long
    Dim nxt As Long

    nxt = InStr(at + 1, json, """id"":", vbTextCompare)
    CrownItemEnd = IIf(nxt = 0, Len(json), nxt - 1)
End Function


' The text of one field, looked for after a given point.
Private Function CrownJsonText(ByVal json As String, ByVal from_ As Long, _
                               ByVal field As String) As String
    Dim at As Long, stop_ As Long
    Dim ch As String

    at = InStr(from_, json, """" & field & """:""", vbTextCompare)
    If at = 0 Then Exit Function

    at = at + Len(field) + 4
    stop_ = at

    Do While stop_ <= Len(json)
        ch = Mid$(json, stop_, 1)

        If ch = "\" Then
            stop_ = stop_ + 2
        ElseIf ch = """" Then
            Exit Do
        Else
            stop_ = stop_ + 1
        End If
    Loop

    CrownJsonText = Replace(Mid$(json, at, stop_ - at), "\/", "/")
End Function


' The sheet every run writes to.
Private Function CrownRunSheet(Optional ByVal keep As Boolean = False) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("RunLog")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = "RunLog"
    End If

    ' Kept, but not for ever: past 2000 lines it starts again.
    If keep And ws.Cells(ws.Rows.Count, 1).End(xlUp).row < 2000 Then
        Set CrownRunSheet = ws

        Exit Function
    End If

    ws.Cells.ClearContents
    ws.Range("A1:F1").value = Array("When", "Request", "Customer", _
                                    "Down", "Monthly", "What happened")
    ws.Columns(6).ColumnWidth = 80

    Set CrownRunSheet = ws
End Function


' One customer through Verve, its RunLog line written, its price sent.
'
' True when a price reached the website.
Private Function CrownRunVerve(ByVal ws As Worksheet, ByVal row As Long, _
                               ByVal id As Long, ByVal who As String) As Boolean
    Dim down As String, monthly As String, term As String
    Dim note As String, answer As String

    ws.Cells(row, 1).value = Now
    ws.Cells(row, 2).value = id
    ws.Cells(row, 3).value = who & " (Verve)"

    On Error Resume Next
    Err.Clear
    CrownVerveCover = Empty   ' 22 Nov: never the last customer's coverage
    note = CrownVerveQuote(down, monthly, term)
    If Err.Number <> 0 Then note = "Verve: stopped - " & Err.Description
    Err.Clear
    On Error GoTo 0

    ' 24 Nov (Tony: "it simply froze on the login page and usually when it
    ' tries again it would work. did it try twice?"): it did not - with a
    ' United price on the card, Verve was never tried again. No price and
    ' not a "no" from Verve: one more go, in a fresh window, before giving up.
    Dim firstNote As String, stillWhy As String
    ' (Not when the request itself is missing an answer - the same gap stops it again.)
    If Len(down) = 0 And Len(monthly) = 0 And Not CrownIsRejection(note) _
       And InStr(1, note, "on the quote request", vbTextCompare) = 0 Then
        If CrownQuoteStillWanted(id, "verve", stillWhy) Then
            firstNote = note
            Application.Wait Now + TimeValue("0:00:10")

            On Error Resume Next
            Err.Clear
            CrownVerveCover = Empty
            note = CrownVerveQuote(down, monthly, term)
            If Err.Number <> 0 Then note = "Verve: stopped - " & Err.Description
            Err.Clear
            On Error GoTo 0

            If Len(down) > 0 Or Len(monthly) > 0 Then
                note = "first try failed (" & Left$(firstNote, 120) & "), second try worked: " & note
            Else
                note = "tried twice - 1st: " & Left$(firstNote, 120) & " / 2nd: " & note
            End If
        End If
    End If

    ' 19 Nov: left to staff while Verve was running - nothing put on the card.
    Dim whyLeft As String
    If Len(down) > 0 Or Len(monthly) > 0 Then
        If Not CrownQuoteStillWanted(id, "verve", whyLeft) Then
            If InStr(1, whyLeft, "left to staff", vbTextCompare) > 0 Then
                note = Trim$(note & " - Verve finished after the request was left to staff, its price was NOT put on the website")
                down = "": monthly = ""
                CrownRunVerve = True             ' not a failure to report back
            End If
        End If
    End If

    If Len(down) > 0 Or Len(monthly) > 0 Then
        answer = CrownQuoteResult(id, _
            CrownWithCover(Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due"), Empty, True, CrownVerveCover), _
            CrownWithCover(Empty, Array("Verve", "quoted", down, monthly, term, "the quoting tool", "autopay", CrownVerveFirstDue), False, CrownVerveCover))

        If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
            CrownRunVerve = True
            note = note & " - sent"
            CrownLogQuoteHistory "Verve", down, monthly, term

            ' And the direct bill row (5 Pay 16.67% Down - no CC, no EFT).
            If Len(CrownVerveDirectDown) > 0 Or Len(CrownVerveDirectMonthly) > 0 Then
                If InStr(1, CrownQuoteResult(id, _
                        CrownWithCover(Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due"), Empty, True, CrownVerveCover), _
                        CrownWithCover(Empty, Array("Verve", "quoted", CrownVerveDirectDown, CrownVerveDirectMonthly, term, "the quoting tool", "direct", CrownVerveDirectFirstDue), False, CrownVerveCover)), _
                        """ok"":true", vbTextCompare) > 0 Then
                    note = note & " / direct bill: down " & CrownVerveDirectDown & ", monthly " & CrownVerveDirectMonthly
                    CrownLogQuoteHistory "Verve (direct bill)", CrownVerveDirectDown, CrownVerveDirectMonthly, term
                End If
            End If

            ' 18 Nov: the other first-payment wait of each, for staff only.
            If Len(CrownVerveAuto2Down) > 0 Then
                CrownQuoteResult id, Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due", "note"), _
                    Array("Verve", "quoted", CrownVerveAuto2Down, CrownVerveAuto2Monthly, term, "the quoting tool", "autopay2", _
                          CrownVerveAuto2FirstDue, "5 Pay 16.67% Down CC (17 days)")
                note = note & " / auto pay 17 days: down " & CrownVerveAuto2Down
            End If

            If Len(CrownVerveDirect2Down) > 0 Then
                CrownQuoteResult id, Array("carrier", "state", "down", "monthly", "term", "who", "plan", "due", "note"), _
                    Array("Verve", "quoted", CrownVerveDirect2Down, CrownVerveDirect2Monthly, term, "the quoting tool", "direct2", _
                          CrownVerveDirect2FirstDue, "5 Pay 16.67% Down 30 Day Due")
                note = note & " / direct bill 30 days: down " & CrownVerveDirect2Down
            End If
        Else
            note = note & " - the website refused it: " & Left$(answer, 90)
        End If
    ElseIf CrownIsRejection(note) Then
        ' Verve said no ("Full coverage not accepted on the vehicle", ...).
        ' That IS the answer: on the website as declined - staff see it,
        ' the customer does not - and Verve is not tried again for them.
        answer = CrownQuoteResult(id, _
            Array("carrier", "state", "note", "who"), _
            Array("Verve", "declined", Left$(note, 240), "the quoting tool"))

        If InStr(1, answer, """ok"":true", vbTextCompare) > 0 Then
            CrownRunVerve = True
            note = "REJECTED by Verve - on the website as declined, not tried again: " & note
        Else
            note = note & " - the website refused the rejection: " & Left$(answer, 90)
        End If
    End If

    ws.Cells(row, 4).value = down
    ws.Cells(row, 5).value = monthly
    ws.Cells(row, 6).value = note
End Function


' One line on RunLog for something the timer would otherwise have said in
' a box.
Public Sub CrownAutoNote(ByVal what As String)
    Dim ws As Worksheet
    Dim row As Long

    Set ws = CrownRunSheet(True)
    row = ws.Cells(ws.Rows.Count, 1).End(xlUp).row + 1
    If row < 2 Then row = 2

    ws.Cells(row, 1).value = Now
    ws.Cells(row, 6).value = what
End Sub


' Every quote that goes out, written on Output History: the customer's
' row as it stands on Output (row 2 - the one being quoted), the time,
' and the carrier and figures in four columns of their own at the end.
' Tony, 24 Oct: "every time a quote goes out it should be recorded there".
Public Sub CrownLogQuoteHistory(ByVal carrier As String, ByVal down As String, _
                                ByVal monthly As String, ByVal term As String)
    Dim output As Worksheet, history As Worksheet
    Dim columns As Long, row As Long, extra As Long

    On Error Resume Next
    Set output = ThisWorkbook.Sheets("Output")
    Set history = ThisWorkbook.Sheets("Output History")

    If output Is Nothing Then Exit Sub

    If history Is Nothing Then
        Set history = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        history.Name = "Output History"
    End If

    columns = output.Cells(1, output.Columns.Count).End(xlToLeft).Column
    If columns < 1 Then Exit Sub

    row = history.Cells(history.Rows.Count, 1).End(xlUp).row + 1

    If row = 2 And Len(CStr(history.Cells(1, 1).value)) = 0 Then
        history.Range(history.Cells(1, 1), history.Cells(1, columns)).value = _
            output.Range(output.Cells(1, 1), output.Cells(1, columns)).value
    End If

    history.Range(history.Cells(row, 1), history.Cells(row, columns)).value = _
        output.Range(output.Cells(2, 1), output.Cells(2, columns)).value

    ' The quote itself, after the customer's columns.
    extra = Application.WorksheetFunction.Max(columns, history.Cells(1, history.Columns.Count).End(xlToLeft).Column) + 1
    If CStr(history.Cells(1, extra - 1).value) = "Quote term" Then extra = extra - 5

    history.Cells(1, extra).value = "Quote sent"
    history.Cells(1, extra + 1).value = "Quote carrier"
    history.Cells(1, extra + 2).value = "Quote down"
    history.Cells(1, extra + 3).value = "Quote monthly"
    history.Cells(1, extra + 4).value = "Quote term"

    history.Cells(row, extra).value = Now
    history.Cells(row, extra + 1).value = carrier
    history.Cells(row, extra + 2).value = down
    history.Cells(row, extra + 3).value = monthly
    history.Cells(row, extra + 4).value = term
    On Error GoTo 0
End Sub
