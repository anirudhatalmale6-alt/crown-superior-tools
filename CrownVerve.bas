Attribute VB_Name = "CrownVerve"
Option Explicit

' The Verve leg of CrownRunQuotes.
'
' (The module is CrownVerve, not CrownVerveQuote: VBA will not call a
' procedure that has the same name as the module it lives in.)
'
' His FillVerve macro types the customer in and stops on the Coverages
' page. Everything after that he did by hand, and described it:
'
'   "on coverage place it will click next at bottom of page ... then
'    underwriting questions which will be the same then next then select
'    payment plan direct bill pay 16.67% then next once it is showing
'    quote we need it to run the mvr ... clicking next and there will be
'    a pop up which will either tell you it needs to run mvr or that it is
'    going to final screen and you cant go back. it never wants to do
'    that. ... once mvr is ran it will say ... that it was successful. it
'    now needs to scrape the rates for not the initial one selected but
'    the one circled."
'
'   "5 Pay 16.67% Down CC 30 Day Due this is the rate to scrape to quote"
'
' So this does exactly that, on the browser FillVerve left open, and
' hands back the down payment and the instalment off that one row.


' The pay plan the customer is quoted on. Found by its words, not by its
' place in the table: the table is sorted by down payment, so the row it
' sits on moves from one customer to the next.
Private Const VERVE_PLAN As String = "5 Pay 16.67% Down CC 30 Day Due"

' The direct bill row - no CC, no EFT (Tony, 24 Oct: "the one that doesnt
' say cc or eft"). Read from the same table, after the CC one.
Private Const VERVE_DIRECT_PLAN As String = "5 Pay 16.67% Down"

Public CrownVerveDirectDown As String
Public CrownVerveDirectMonthly As String

' 18 Nov (Tony: "4 quotes from each company"): the other first-payment
' wait of each - staff see them on the website card, customers do not.
Private Const VERVE_PLAN_2 As String = "5 Pay 16.67% Down CC"               ' auto pay, 17 days
Private Const VERVE_DIRECT_PLAN_2 As String = "5 Pay 16.67% Down 30 Day Due" ' direct bill, 30 days
Public CrownVerveAuto2Down As String, CrownVerveAuto2Monthly As String, CrownVerveAuto2FirstDue As String
Public CrownVerveDirect2Down As String, CrownVerveDirect2Monthly As String, CrownVerveDirect2FirstDue As String
' First payment due date of each (29 Oct), from the pay plan's Due Date column.
Public CrownVerveFirstDue As String
Public CrownVerveDirectFirstDue As String

' 2 Nov (Tony): Verve's first quote page now asks for the Company -
' "Benchmark Insurance Company" or "Trisura Insurance Company" (LOB then
' Benchmark 1.2 / Verve 1.2). "Benchmark" or "Trisura"; empty = Benchmark,
' which is what automatic quoting uses ("tool has to select benchmark
' insurance where shown").
Public CrownVerveCompany As String
Public CrownVerveCover As Variant   ' 22 Nov: BI, PD, MP, UMB, UMP, um, ded1-4 off the View Quote page (CrownVerveReadCover)

' The start of the ids on Policy Info / Drivers / Vehicles, read off the page
' by CrownVerveIdStart (3 Nov) - FillVerve uses it.
Public CrownVP As String

' Words that only appear on the pages they belong to.
Private Const ON_COVERAGES As String = "Vehicle Level Coverages"
Private Const ON_QUESTIONS As String = "Are all residents of the household"
Private Const ON_BILLING As String = "Billing Information"

' How many times Next is pressed looking for the quote screen before
' giving up. Coverages, questions, billing and one spare.
Private Const VERVE_MOST_PAGES As Long = 6


' Quote this customer with Verve. The customer must already be loaded -
' the runner does that before United.
'
' Returns a note for the RunLog. down/monthly are left empty when there
' is no price, and the note says why.
Public Function CrownVerveQuote(ByRef down As String, ByRef monthly As String, _
                                ByRef term As String, Optional ByVal keepOpen As Boolean = False) As String
    Dim drv As ChromeDriver
    Dim opened As Long
    Dim note As String

    down = ""
    monthly = ""
    term = ""
    CrownLastAlert = ""

    If DrvCol Is Nothing Then Set DrvCol = New Collection
    opened = DrvCol.Count

    ' His own macro for everything up to the Coverages page.
    On Error Resume Next
    Err.Clear
    FillVerve
    If Err.Number <> 0 Then note = "FillVerve stopped: " & Err.Description
    Err.Clear
    On Error GoTo 0

    If DrvCol.Count <= opened Then
        CrownVerveQuote = Trim$("Verve: FillVerve never opened a browser. " & note & " " & CrownLastAlert)

        Exit Function
    End If

    Set drv = DrvCol(DrvCol.Count).ChrmDriver

    ' Any error from his helpers ends up here rather than leaving the
    ' window open.
    On Error Resume Next
    Err.Clear
    ErrorText = ""
    note = CrownVerveFinish(drv, down, monthly, term)
    If Err.Number <> 0 Then note = "Verve: stopped - " & IIf(Len(ErrorText) > 0, ErrorText, Err.Description)
    Err.Clear
    On Error GoTo 0

    ' Close the window so a batch does not leave one open per customer
    ' (left open when a person started it from the QuotePay sheet).
    If Not keepOpen Then
        On Error Resume Next
        drv.Quit
        DrvCol.Remove DrvCol.Count
        On Error GoTo 0
    End If

    CrownVerveQuote = note
End Function


' The two Verve buttons (Alt+F8 CrownMakeVerveButtons puts them on the sheet).
'
' 8 Nov (Tony: "straight from the tool ... not going to benchmark but using
' the old system"): Verve closed the Trisura line (R-1079 "Software Update
' in progress, please see Verve 1.2"), so the Trisura half of the button
' now quotes Benchmark as well. Whichever half is pressed, it is Benchmark.
Public Sub FillVerveTrisura()
    CrownAutoHoldOff                            ' 17 Nov: automatic quoting waits while this is done by hand
    CrownVerveCompany = "Benchmark"
    FillVerve
    CrownVerveCompany = ""
End Sub

Public Sub FillVerveBenchmark()
    CrownAutoHoldOff                            ' 17 Nov: automatic quoting waits while this is done by hand
    CrownVerveCompany = "Benchmark"
    FillVerve
    CrownVerveCompany = ""
End Sub


' Chooses the Company (and, if it came up empty, the LOB) on Verve's first
' page. Safe to call more than once: "already" when it is chosen. Returns
' what happened, for QuoteLook.
Public Function CrownVervePickCompany(ByVal drv As Object, Optional ByVal waitSeconds As Long = 0, Optional ByVal force As Boolean = False) As String
    Dim want As String, answer As String, tries As Long, started As Date

    want = IIf(Len(CrownVerveCompany) > 0, CrownVerveCompany, "Benchmark")

    ' Never the reason FillVerve stops: whatever goes wrong here is only noted.
    On Error Resume Next

    ' The Company box only appears once the ZIP has been looked up (City /
    ' State / County show first) - so it may need a moment.
    started = Now
    Do
        answer = CStr(drv.ExecuteScript(CrownVerveComboJs(), Array("Company", want, IIf(force, "1", ""))))
        If Left$(answer, 2) <> "no" Or (Now - started) * 86400 >= waitSeconds Then Exit Do
        drv.Wait 1000
        DoEvents
    Loop

    For tries = 1 To 3
        If tries > 1 Or Left$(answer, 6) <> "opened" Then answer = CStr(drv.ExecuteScript(CrownVerveComboJs(), Array("Company", want, IIf(force, "1", ""))))

        If Left$(answer, 7) = "already" Or Left$(answer, 2) = "no" Then Exit For
        force = False   ' cleared once - after that a Benchmark showing is a Benchmark chosen

        drv.Wait 900
        answer = CStr(drv.ExecuteScript(CrownVerveItemJs(), want))
        If Left$(answer, 7) = "clicked" Then drv.FindElementByCss("[data-crown-item]").Click   ' a real click
        drv.Wait 2500
    Next tries

    CrownVervePickCompany = "Company " & want & ": " & answer

    ' Not chosen: the whole page goes on QuoteLook, so the box can be found.
    If waitSeconds > 0 And Left$(answer, 7) <> "already" Then
        CrownNotePage drv, "Verve first page: Company " & want & " NOT chosen (" & answer & ")"
    End If

    ' The LOB follows the Company; if it is still empty, its first choice.
    answer = CStr(drv.ExecuteScript(CrownVerveComboJs(), Array("LOB", "")))
    If answer = "opened" Then
        drv.Wait 900
        answer = CStr(drv.ExecuteScript(CrownVerveItemJs(), ""))
        If Left$(answer, 7) = "clicked" Then drv.FindElementByCss("[data-crown-item]").Click
        drv.Wait 1500
    End If

    CrownVervePickCompany = CrownVervePickCompany & " / LOB: " & answer
    CrownNoteBlocker "Verve first page: " & CrownVervePickCompany
End Function

' 3 Nov: past the first page, FillVerve fills Policy Info / Drivers /
' Vehicles by fixed ids that all start "P_L_v212w2" - the Verve 1.1 screens.
' On Benchmark 1.2 it got to Policy Info and stopped before the address,
' so the start of those ids is read off the page instead (the address box
' "..._t0_PolicyHolderAddressControl_HouseNumber"). FillVerve uses CrownVP.
' If the box is not there at all, the whole page goes on QuoteLook so the
' new ids can be seen.
Public Function CrownVerveIdStart(ByVal drv As Object) As String
    Dim answer As String, started As Date

    CrownVerveIdStart = "P_L_v212w2"
    started = Now

    Do
        answer = ""
        On Error Resume Next
        answer = CStr(drv.ExecuteScript( _
            "var e=document.querySelector('[id$=_t0_PolicyHolderAddressControl_HouseNumber]')||document.querySelector('[id*=PolicyHolderAddressControl_HouseNumber]');" & _
            "if(!e)return '';var m=e.id.match(/^(.*?)_t0_PolicyHolderAddressControl_HouseNumber/);return m?m[1]:'';"))
        Err.Clear
        On Error GoTo 0

        If Len(answer) > 0 Then Exit Do
        If (Now - started) * 86400 > 30 Then Exit Do
        drv.Wait 1000
        DoEvents
    Loop

    If Len(answer) = 0 Then
        CrownNotePage drv, "Verve Policy Info page: no address box (..._PolicyHolderAddressControl_HouseNumber) found"
        Exit Function
    End If

    If answer <> CrownVerveIdStart Then CrownNoteBlocker "Verve Policy Info page: ids start " & answer & " (were P_L_v212w2)"
    CrownVerveIdStart = answer
End Function

' Presses Continue on Verve's first page and makes sure it took.
'
' 2 Nov: the id changed when Verve added the Company box ("..._CSLCallback
' Panel_ContinueButton not found"), so the button is found by its word. The
' first word-finder then pressed the button's inner "_I" input, which Verve
' ignores - QuoteLook showed "Continue clicked ..._ContinueButton_I" and the
' page stayed put. So now: wait until Verve is not busy (the Company box
' loads in the background and a press during that is dropped), press the
' button itself, and if the page has not moved after 10 seconds, try the
' next way of pressing it - the button's own press, its inner box, a script
' press. Stops at the first one that moves the page on.
Public Sub CrownVerveContinue(ByVal drv As Object)
    Dim answer As String, state As String, started As Date, pressed As Date
    Dim way As Long, tried As String, r1079 As Long

    started = Now

    For way = 0 To 3
        ' Not while a look-up is still running.
        Do
            state = CrownVerveFirstPageState(drv)
            If state <> "busy" Or (Now - started) * 86400 > 40 Then Exit Do
            drv.Wait 700
            DoEvents
        Loop
        If state = "moved" Then Exit For

        ' The button - up to 20 seconds for it to show.
        Do
            answer = ""
            On Error Resume Next
            answer = CStr(drv.ExecuteScript(CrownVerveContinueJs(), way))
            If Left$(answer, 4) = "mark" Then drv.FindElementByCss("[data-crown-go]").Click   ' a real click
            Err.Clear
            On Error GoTo 0

            If answer <> "none" Or (Now - started) * 86400 > 20 Then Exit Do
            drv.Wait 1000
            DoEvents
        Loop

        If answer = "none" Then
            If way = 0 Then
                CrownNotePage drv, "Verve first page: no Continue button found"
                CrownLastAlert = "Verve: the first page has no Continue button the tool can find - QuoteLook has the page"
                Err.Raise vbObjectError + 712, "CrownVerveContinue", CrownLastAlert
            End If

            Exit For   ' it went away after an earlier press - the page moved
        End If

        tried = tried & IIf(Len(tried) > 0, ", ", "") & answer
        CrownNoteBlocker "Verve first page: Continue " & answer

        ' Did it take? A look-up running counts as taking (up to a minute).
        pressed = Now
        Do
            drv.Wait 1000
            DoEvents

            ' 20 Nov (Tony, Johnny Harris): "(R-1079) Software update in
            ' progress, please select Benchmark Insurance Company" - the
            ' Company box had gone back to Trisura. OK, Benchmark again, and
            ' the presses start over (twice at most).
            If r1079 < 2 And CrownVerveR1079(drv) Then
                r1079 = r1079 + 1
                CrownNoteBlocker "Verve first page: R-1079 (select Benchmark) - choosing Benchmark again"
                CrownVervePickCompany drv, 15, True   ' cleared and chosen again - its "Benchmark" had not counted
                way = -1
                Exit Do
            End If

            state = CrownVerveFirstPageState(drv)
            If state = "moved" Then Exit For
            If state <> "busy" And (Now - pressed) * 86400 > 10 Then Exit Do
        Loop While (Now - pressed) * 86400 < 60
    Next way

    If state = "moved" Or answer = "none" Then Exit Sub

    CrownNotePage drv, "Verve first page: Continue pressed 4 ways (" & tried & ") and the page did not move"
    CrownLastAlert = "Verve: Continue on the first page did nothing - QuoteLook has the page"
    Err.Raise vbObjectError + 712, "CrownVerveContinue", CrownLastAlert
End Sub

' 20 Nov (Tony, Corrine Mack: "tool should select arkansas"): the driver's DL
' State was never filled in, so Verve kept its own Georgia for an Arkansas
' licence. Found by its "DL State" label (the box after it), opened, and the
' state picked by its two letters - AR - with a real click. Nothing done when
' the request has no state or the box already shows it.
Public Sub CrownVerveDLState(ByVal drv As Object, ByVal state As String)
    Dim answer As String, full As String

    state = UCase$(Trim$(state))
    If Len(state) = 0 Then Exit Sub
    full = UCase$(stateshort(state))        ' AR or Arkansas -> ARKANSAS

    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "var want=arguments[0],full=arguments[1],labs=[].slice.call(document.querySelectorAll('td,span,label,div,th')).filter(function(e){return vis(e)&&/^\*?\s*DL\s*State\s*:?$/i.test((e.innerText||'').replace(/\s+/g,' ').trim());}),lab=labs[labs.length-1];" & _
        "if(!lab)return 'no DL State box';" & _
        "var inp=[].slice.call(document.querySelectorAll('input')).filter(function(x){return x.type!=='hidden'&&vis(x)&&(lab.compareDocumentPosition(x)&4);})[0];" & _
        "if(!inp)return 'no DL State input';var v=(inp.value||'').trim().toUpperCase();" & _
        "if(v===want||v.indexOf(want+' ')===0||(full&&v.indexOf(full)>=0))return 'already '+inp.value;" & _
        "var c=null;try{c=ASPxClientControl.GetControlCollection().Get(inp.id.replace(/_I$/,''));}catch(e){}" & _
        "if(c&&c.ShowDropDown){c.ShowDropDown();}else{inp.click();}return 'opened '+inp.value;", state, full))

    If Left$(answer, 6) = "opened" Then
        drv.Wait 800
        answer = answer & " -> " & CStr(drv.ExecuteScript( _
            "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
            "var want=arguments[0],full=arguments[1],o=document.querySelectorAll('[data-crown-st]');for(var q=0;q<o.length;q++)o[q].removeAttribute('data-crown-st');" & _
            "var td=[].slice.call(document.querySelectorAll('td')).filter(function(t){return vis(t)&&!t.querySelector('td')&&((t.innerText||'').trim().toUpperCase()===want||(t.innerText||'').trim().toUpperCase()===full);})[0];" & _
            "if(!td)return 'no '+want+' in the list';var row=td.closest('tr')||td;row.setAttribute('data-crown-st','1');return 'chose '+(row.innerText||'').replace(/\s+/g,' ').trim();", state, full))
        If InStr(answer, "-> chose") > 0 Then drv.FindElementByCss("[data-crown-st]").Click   ' a real click
        drv.Wait 900
    End If

    CrownNoteBlocker "Verve DL State " & state & ": " & answer
    Err.Clear
    On Error GoTo 0
End Sub

' The request's relation in Verve's own words (Tony's screenshot, 20 Nov: the
' list reads "Spouse of Policyholder", "Child of Policyholder", "Other Relation
' to Policyholder", ... - there is no "Relative" and no plain "Other"). A Like
' pattern for SelectDropdown; anything not listed is Other Relation.
Public Function CrownVerveRelationPattern(ByVal relation As String) As String
    Dim r As String

    r = LCase$(Trim$(relation))

    Select Case True
        Case r Like "*spouse*", r Like "*husband*", r Like "*wife*": CrownVerveRelationPattern = "SPOUSE OF*"
        Case r Like "*child*", r Like "*son*", r Like "*daughter*": CrownVerveRelationPattern = "CHILD OF*"
        Case r Like "*parent*", r Like "*mother*", r Like "*father*": CrownVerveRelationPattern = "PARENT OF*"
        Case r Like "*guardian*": CrownVerveRelationPattern = "GUARDIAN OF*"
        Case Else: CrownVerveRelationPattern = "OTHER RELATION*"
    End Select
End Function

' 20 Nov (Tony, Corrine Mack: "(R-174) Driver Relation to Policy Holder is
' required" - LeAnthony is a "Relative", which Verve does not list, so the box
' stayed on None. "on verve it should select other"). After the driver's
' relation has been chosen: still None or empty, the request's own word is
' tried once more (trimmed), then Other. QuoteLook says what was done.
Public Sub CrownVerveRelationCheck(ByVal drv As Object, ByVal relation As String)
    Dim inp As String, lst As String, v As String, answer As String, want As Variant

    inp = CrownVP & "_t1_c0w0_PC_t1_RelationToPolicyHolderInsCombo_D_I"
    lst = CrownVP & "_t1_c0w0_PC_t1_RelationToPolicyHolderInsCombo_D_DDD_L_LBT"

    On Error Resume Next

    For Each want In Array(CrownVerveRelationPattern(relation), "OTHER RELATION*")
        v = Trim$(CStr(drv.ExecuteScript("var e=document.getElementById(arguments[0]);return e?e.value:'';", inp)))
        If Len(v) > 0 And LCase$(v) <> "none" Then Exit For
        If Len(want) = 0 Then GoTo NextWant

        drv.ExecuteScript "var c=null;try{c=ASPxClientControl.GetControlCollection().Get(arguments[0].replace(/_I$/,''));}catch(e){}" & _
                          "if(c&&c.ShowDropDown){c.ShowDropDown();}else{var i=document.getElementById(arguments[0]);if(i)i.click();}", inp
        drv.Wait 700
        answer = CStr(drv.ExecuteScript( _
            "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
            "var l=document.getElementById(arguments[0])||document,w=arguments[1].toLowerCase(),seen=[];" & _
            "var o=document.querySelectorAll('[data-crown-rel]');for(var q=0;q<o.length;q++)o[q].removeAttribute('data-crown-rel');" & _
            "var td=[].slice.call(l.querySelectorAll('td')).filter(function(t){return vis(t)&&!t.querySelector('td');});" & _
            "var pre=w.replace(/\*+$/,'');for(var q=0;q<td.length;q++){var x=(td[q].innerText||'').trim();if(x)seen.push(x);if(x.toLowerCase().indexOf(pre)===0){td[q].setAttribute('data-crown-rel','1');return 'mark '+x;}}" & _
            "return 'not in the list ('+seen.slice(0,15).join(', ')+')';", lst, CStr(want)))
        If Left$(answer, 4) = "mark" Then drv.FindElementByCss("[data-crown-rel]").Click   ' a real click
        drv.Wait 900
        CrownNoteBlocker "Verve driver relation '" & relation & "' showed '" & v & "' - " & want & ": " & answer
NextWant:
    Next want

    ' 20 Nov (Tony: still R-174 with this installed): the list click did not
    ' take. Last resort through the box's own DevExpress control - the item
    ' whose text is the relation, else one starting with "Other" - which is
    ' what a Save posts back.
    v = Trim$(CStr(drv.ExecuteScript("var e=document.getElementById(arguments[0]);return e?e.value:'';", inp)))
    If Len(v) = 0 Or LCase$(v) = "none" Then
        answer = CStr(drv.ExecuteScript( _
            "var c=null;try{c=ASPxClientControl.GetControlCollection().Get(arguments[0].replace(/_I$/,''));}catch(e){}" & _
            "if(!c||!c.GetItemCount)return 'no control';var w=(arguments[1]||'').toLowerCase().replace(/\*+$/,''),n=c.GetItemCount(),seen=[],pick=-1,oth=-1;" & _
            "for(var i=0;i<n;i++){var it=c.GetItem(i),t=((it.texts&&it.texts.length?it.texts.join(' '):it.text)||'').trim();seen.push(t);" & _
            "var parts=(it.texts&&it.texts.length?it.texts:[it.text]).map(function(x){return (x||'').trim().toLowerCase();});" & _
            "if(pick<0&&w&&parts.some(function(x){return x.indexOf(w)===0;}))pick=i;if(oth<0&&parts.some(function(x){return /^other\b/.test(x);}))oth=i;}" & _
            "if(pick<0)pick=oth;if(pick<0)return 'no '+w+' and no Other ('+seen.join(', ')+')';" & _
            "c.SetSelectedIndex(pick);try{if(c.RaiseValueChangedEvent)c.RaiseValueChangedEvent();}catch(e){}" & _
            "return 'set '+seen[pick]+' (list: '+seen.slice(0,12).join(', ')+')';", inp, CrownVerveRelationPattern(relation)))
        drv.Wait 900
        CrownNoteBlocker "Verve driver relation '" & relation & "' still '" & v & "' - through the box itself: " & answer
    End If

    Err.Clear
    On Error GoTo 0
End Sub

' Verve's "(R-1079) ... please select Benchmark Insurance Company" message on
' screen: its OK is pressed and True comes back.
Private Function CrownVerveR1079(ByVal drv As Object) As Boolean
    Dim answer As String

    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "var m=[].slice.call(document.querySelectorAll('li,td,span,div')).filter(function(e){return vis(e)&&!e.children.length&&/R-1079|select Benchmark Insurance Company/i.test(e.innerText||'');})[0];" & _
        "if(!m)return '';var box=m.closest('[class*=dxpc],[class*=Popup],[id*=Pop]')||document;" & _
        "var ok=[].slice.call(box.querySelectorAll('input[type=button],button,a,div,span,td')).filter(function(x){return vis(x)&&((x.value||'')+' '+(x.innerText||'')).replace(/\s+/g,' ').trim().toUpperCase()==='OK'&&!x.querySelector('div,span,td');})[0];" & _
        "if(ok)ok.click();return 'r1079';"))
    Err.Clear
    On Error GoTo 0

    If answer = "r1079" Then
        drv.Wait 1200
        CrownVerveR1079 = True
    End If
End Function

' "moved" when the next thing is there (the existing-client pop-up or the
' address page), "busy" while Verve is still loading something, "here"
' otherwise.
Private Function CrownVerveFirstPageState(ByVal drv As Object) As String
    On Error Resume Next
    CrownVerveFirstPageState = "here"
    CrownVerveFirstPageState = CStr(drv.ExecuteScript( _
        "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "if(document.querySelector('[id*=PolicyHolderAddressControl]'))return 'moved';" & _
        "var nc=[].slice.call(document.querySelectorAll('[id*=NewClientButton],input[type=button],button,a,div,span,td')).filter(function(x){" & _
        "return vis(x)&&(/NewClientButton/i.test(x.id)||((x.value||'')+' '+(x.innerText||'')).replace(/\s+/g,' ').trim().toLowerCase()==='new client');});" & _
        "if(nc.length)return 'moved';" & _
        "try{var cc=ASPxClientControl.GetControlCollection(),busy=false;cc.ForEachControl(function(c){try{if(c.InCallback&&c.InCallback())busy=true;}catch(x){}});if(busy)return 'busy';}catch(x){}" & _
        "var lp=[].slice.call(document.querySelectorAll('[id*=LoadingPanel],.dxlpLoadingPanel,[class*=dxlpLoadingPanel]')).filter(vis);" & _
        "if(lp.length)return 'busy';" & _
        "return 'here';"))
    Err.Clear
End Function

' Finds the Continue button itself - not its inner "_I" input or "_CD" box
' - and, by way: 0 marks it for a real click, 1 uses the button's own press
' (DevExpress DoClick), 2 marks its inner box for a real click, 3 a script
' press. "none" when there is no Continue on the page.
Private Function CrownVerveContinueJs() As String
    CrownVerveContinueJs = _
        "var way=+arguments[0];function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "var root=function(x){var b=x.id?document.getElementById(x.id.replace(/_(I|CD|B)$/,'')):null;if(b&&b!==x&&vis(b))return b;" & _
        "var p=x.closest('[class*=dxbButton]');return p&&vis(p)?p:x;};" & _
        "var c=[].slice.call(document.querySelectorAll('[id$=ContinueButton]')).filter(vis);" & _
        "if(!c.length)c=[].slice.call(document.querySelectorAll('input[type=button],input[type=submit],button,a,div[id*=Continue],span[id*=Continue],td[id*=Continue]')).filter(function(x){" & _
        "if(!vis(x)||x.disabled)return false;var t=((x.value||'')+' '+(x.innerText||'')).replace(/\s+/g,' ').trim().toLowerCase();" & _
        "return t==='continue'&&!x.querySelector('button');}).map(root);" & _
        "if(!c.length)return 'none';var b=c[0];" & _
        "var o=document.querySelectorAll('[data-crown-go]');for(var q=0;q<o.length;q++)o[q].removeAttribute('data-crown-go');" & _
        "if(way===1){var k=null;try{k=ASPxClientControl.GetControlCollection().Get(b.id);}catch(x){}if(k&&k.DoClick){k.DoClick();return 'pressed (own press) '+b.id;}way=3;}" & _
        "if(way===2){var cd=document.getElementById(b.id+'_CD')||b.querySelector('div,span')||b;cd.setAttribute('data-crown-go','1');return 'mark (inner box) '+(cd.id||cd.tagName);}" & _
        "if(way===3){['mousedown','mouseup','click'].forEach(function(n){b.dispatchEvent(new MouseEvent(n,{bubbles:true,cancelable:true,view:window}));});return 'pressed (script) '+b.id;}" & _
        "b.setAttribute('data-crown-go','1');return 'mark '+(b.id||b.tagName);"
End Function

' Finds the drop-down beside the label (Company / LOB). "already <value>"
' when it holds the wanted one (or anything, when nothing is wanted) -
' unless the third argument forces it: then the box is cleared first so the
' choice is made again (Verve's R-1079 with Benchmark showing, 20 Nov),
' "opened" after opening it, "no <label> box" when the page has none.
Private Function CrownVerveComboJs() As String
    CrownVerveComboJs = _
        "var lab=arguments[0],want=(arguments[1]||'').toLowerCase();" & _
        "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "var ls=[].slice.call(document.querySelectorAll('td,span,label,div')).filter(function(e){return vis(e)&&(e.innerText||'').trim().toLowerCase()===lab.toLowerCase()&&!e.querySelector('input');});" & _
        "if(!ls.length)return 'no '+lab+' box';" & _
        "var row=ls[0].closest('tr')||ls[0].parentElement;" & _
        "var inp=[].slice.call(row.querySelectorAll('input')).filter(function(x){return x.type!=='hidden'&&vis(x);})[0];" & _
        "if(!inp)return 'no '+lab+' input';var v=(inp.value||'').toLowerCase();" & _
        "var c=null;try{c=ASPxClientControl.GetControlCollection().Get(inp.id.replace(/_I$/,''));}catch(e){}" & _
        "if(arguments[2]){try{if(c&&c.SetSelectedIndex)c.SetSelectedIndex(-1);}catch(e){}}else " & _
        "if(want?v.indexOf(want)>=0:v!=='')return 'already '+inp.value;" & _
        "if(c&&c.ShowDropDown){c.ShowDropDown();}else{inp.focus();inp.click();var b=row.querySelector('[id$=_B-1],td[id*=_B]');if(b)b.click();}" & _
        "return 'opened';"
End Function

' Clicks the open drop-down's item: the one containing the wanted word, or
' the first one when nothing is wanted.
Private Function CrownVerveItemJs() As String
    CrownVerveItemJs = _
        "var want=(arguments[0]||'').toLowerCase();" & _
        "function vis(e){return !!(e&&e.getClientRects&&e.getClientRects().length);}" & _
        "var items=[].slice.call(document.querySelectorAll('td.dxeListBoxItem,td[class*=ListBoxItem],li,td')).filter(function(e){" & _
        "if(!vis(e)||e.querySelector('td,li,input'))return false;var t=(e.innerText||'').trim();" & _
        "return t&&(want?t.toLowerCase().indexOf(want)>=0&&/insurance company/i.test(t):/listbox/i.test(e.className));});" & _
        "if(!items.length)return 'no '+(want||'first')+' choice in the list';var it=items[0];" & _
        "var o=document.querySelectorAll('[data-crown-item]');for(var q=0;q<o.length;q++)o[q].removeAttribute('data-crown-item');" & _
        "it.setAttribute('data-crown-item','1');return 'clicked '+it.innerText.trim();"
End Function


' The QuotePay sheet's Verve button (8 Nov). His ScrapeVerveQuotePaymentttt
' typed the whole quote into Verve's old pages (Verve 1.1, now closed - it
' never chose Benchmark and every box id was the old one). This quotes on
' Benchmark the way the website's quotes do, and writes the same row on
' QuotePay: VERVE, name, email, phone, first due date, down payment,
' installment. The Verve window is left open to look at.
Public Sub CrownVerveQuotePay()
    Dim arData As Variant, ws As Worksheet, nextRow As Long
    Dim down As String, monthly As String, term As String, note As String

    CrownAutoHoldOff                            ' 17 Nov: automatic quoting waits while this is done by hand

    arData = GetData()
    If IsEmpty(arData) Then
        MsgBox "No Data found Please Import data in output sheet!", vbExclamation
        Exit Sub
    End If
    If IsQuotePayRowsFull() Then Exit Sub

    CrownVerveCompany = "Benchmark"
    note = CrownVerveQuote(down, monthly, term, True)
    CrownVerveCompany = ""

    If Len(down) = 0 And Len(monthly) = 0 Then
        MsgBox "No Verve price, so nothing was written on QuotePay." & vbCrLf & vbCrLf & note, vbExclamation, "Crown Superior"
        Exit Sub
    End If

    Set ws = ThisWorkbook.Sheets("QuotePay")
    nextRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row + 1

    ws.Cells(nextRow, "F").Value = "VERVE"
    ws.Cells(nextRow, "G").Value = arData(1, colDriverFirstName1)
    ws.Cells(nextRow, "H").Value = arData(1, colDriverLastName1)
    ws.Cells(nextRow, "I").Value = arData(1, colDriverEmail1)
    ws.Cells(nextRow, "J").Value = arData(1, colDriverPhone1)
    ws.Cells(nextRow, "L").Value = CrownVerveFirstDue
    ws.Cells(nextRow, "M").Value = down
    ws.Cells(nextRow, "N").Value = monthly

    MsgBox "Complete (Benchmark)." & vbCrLf & vbCrLf & note, vbInformation, "Crown Superior"
End Sub


' Points the tool's Verve buttons at Benchmark (8 Nov - only Benchmark
' quotes now; Verve closed the Trisura line):
'   - the Input sheet's Verve RUN (FillVerve, or the two Trisura/Benchmark
'     halves from 2 Nov, joined back into one) -> FillVerveBenchmark
'   - the QuotePay sheet's Verve button (ScrapeVerveQuotePaymentttt) ->
'     CrownVerveQuotePay
' Safe to run again - it says what it found either way.
Public Sub CrownMakeVerveButtons()
    Dim ws As Worksheet, shp As Shape, nb As Shape
    Dim act As String, macroName As String, found As String, said As String
    Dim halves As Collection, t As Variant

    Set halves = New Collection

    For Each ws In ThisWorkbook.Worksheets
        For Each shp In ws.Shapes
            act = ""
            On Error Resume Next
            act = shp.OnAction
            On Error GoTo 0
            macroName = LCase$(Mid$(act, InStrRev(act, "!") + 1))

            If InStr(1, macroName, "verve", vbTextCompare) > 0 Then
                found = found & "   " & ws.Name & ": '" & shp.Name & "' runs " & Mid$(act, InStrRev(act, "!") + 1) & vbCrLf
            End If

            Select Case macroName
                Case "fillverve"
                    shp.OnAction = "FillVerveBenchmark"
                    said = said & "- " & ws.Name & ": the Verve RUN button now runs FillVerveBenchmark" & vbCrLf
                Case "fillvervetrisura"
                    halves.Add shp
                Case "scrapevervequotepaymentttt"
                    shp.OnAction = "CrownVerveQuotePay"
                    said = said & "- " & ws.Name & ": the Verve button now quotes on Benchmark (CrownVerveQuotePay)" & vbCrLf
            End Select
        Next shp
    Next ws

    ' The two halves of 2 Nov become one "Verve" button again.
    For Each t In halves
        Set shp = t
        Set nb = Nothing
        On Error Resume Next
        Set nb = shp.Parent.Shapes("CrownVerveBenchmark")
        On Error GoTo 0

        If Not nb Is Nothing Then
            shp.Width = nb.Left + nb.Width - shp.Left
            nb.Delete
        End If

        shp.OnAction = "FillVerveBenchmark"
        CrownSetShapeText shp, "Verve"
        said = said & "- " & shp.Parent.Name & ": the two Verve halves are one Verve button again (Benchmark)" & vbCrLf
    Next t

    If Len(said) > 0 Then
        MsgBox "Done:" & vbCrLf & said & vbCrLf & "Press Ctrl+S to keep it.", vbInformation, "Crown Superior"
    ElseIf Len(found) > 0 Then
        MsgBox "Nothing needed changing - the Verve buttons:" & vbCrLf & found, vbInformation, "Crown Superior"
    Else
        MsgBox "No button on any sheet runs a Verve macro, so nothing was changed." & vbCrLf & _
               "Tell me which sheet the Verve button is on.", vbExclamation, "Crown Superior"
    End If
End Sub

Private Sub CrownSetShapeText(ByVal shp As Shape, ByVal text As String)
    On Error Resume Next
    shp.TextFrame2.TextRange.text = text
    If Err.Number <> 0 Then
        Err.Clear
        shp.TextFrame.Characters.text = text
    End If
    ' Two words in half a button: smaller, and allowed to wrap.
    shp.TextFrame2.WordWrap = msoTrue
    If shp.TextFrame2.TextRange.Font.Size > 9 Then shp.TextFrame2.TextRange.Font.Size = 9
    On Error GoTo 0
End Sub


' Verve's own error lines on the page now: required boxes, red messages,
' an open message panel. "" when there are none.
Private Function CrownVervePageErrors(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVervePageErrors = CStr(drv.ExecuteScript( _
        "function t(x){return (x||'').replace(/\s+/g,' ').trim();}var out=[];" & _
        "[].forEach.call(document.querySelectorAll('.dxeErrorCell,.dxeErrorFrame td,[class*=""rror""],[class*=""alidation""],.dxpc-content,.dxpcLite .dxpc-content'),function(e){" & _
        "if(!e.getClientRects().length)return;var s=t(e.innerText);if(s&&s.length<200&&out.indexOf(s)<0)out.push(s);});" & _
        "[].forEach.call(document.querySelectorAll('span,div,td,li'),function(e){if(out.length>5||!e.getClientRects().length||e.children.length)return;" & _
        "var c=getComputedStyle(e).color;var s=t(e.innerText);if(s&&s.length<160&&/rgb\(2[0-9][0-9], ?[0-9]{1,2}, ?[0-9]{1,2}\)/.test(c)&&out.indexOf(s)<0)out.push(s);});" & _
        "return out.slice(0,4).join(' / ');"))
    If Err.Number <> 0 Then CrownVervePageErrors = ""
    On Error GoTo 0

    ' 24 Nov: the logo / page names in red came back as the reason ("Verve
    ' said: Verve"). Anything that is only Verve's own name says nothing.
    Dim bits() As String, k As Long, kept As String
    bits = Split(CrownVervePageErrors, " / ")
    For k = 0 To UBound(bits)
        If Len(Trim$(bits(k))) > 3 And LCase$(Trim$(bits(k))) <> "verve" And LCase$(Trim$(bits(k))) <> "verve:" Then
            kept = kept & IIf(Len(kept) > 0, " / ", "") & Trim$(bits(k))
        End If
    Next k
    If Len(CrownVervePageErrors) > 0 Then CrownVervePageErrors = kept
End Function


' Where Verve's browser was when a quote stopped short, in words (24 Nov).
Public Function CrownVerveWhere(ByVal drv As ChromeDriver) As String
    Dim answer As String

    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function t(x){return ((x||'')+'').replace(/\s+/g,' ').trim();}" & _
        "if(document.getElementById('LoginControl_LoginNameTextBox'))return 'still on the Verve sign-in page (it did not sign in)';" & _
        "var b=t(document.body?document.body.innerText:'');" & _
        "if(!b)return 'the Verve page was blank (it never loaded)';" & _
        "if(!document.getElementById('QuotesMenu')&&/sign ?in|log ?in|password/i.test(b.slice(0,400)))return 'on a Verve sign-in page (it did not sign in)';" & _
        "var h=document.querySelector('.dxtc-activeTab,.dxtcActiveTab,.dxtc-activeTab span');" & _
        "var p=location.pathname.split('/').pop()||location.pathname;" & _
        "return 'on Verve page '+p.slice(0,50)+(h?' ('+t(h.innerText).slice(0,40)+')':'');"))
    If Err.Number <> 0 Or Len(answer) = 0 Then answer = "Verve's window did not answer (frozen or closed)"
    On Error GoTo 0

    CrownVerveWhere = answer
End Function

' "QuotesMenu not found" means the page with the Quotes menu never came:
' that menu is only there once signed in.
Private Function CrownVerveAlertWords(ByVal alert As String) As String
    If InStr(1, alert, "QuotesMenu not found", vbTextCompare) > 0 Then
        CrownVerveAlertWords = Replace(alert, "QuotesMenu not found", "the Quotes menu never appeared (not signed in)", , , vbTextCompare)
    Else
        CrownVerveAlertWords = alert
    End If
End Function

' 24 Nov (Tony: "it simply froze on the login page and usually when it
' tries again it would work"): after Login is pressed, up to 30 seconds for
' the Quotes menu; if it has not come, Verve's address again and sign in
' again - twice at most. Never stops FillVerve itself.
Public Sub CrownVerveLoginCheck(ByVal drv As ChromeDriver, ByVal wsInput As Worksheet)
    Dim By As New Selenium.By, Keys As New Selenium.Keys
    Dim started As Date, tries As Long

    On Error Resume Next

    For tries = 1 To 3
        started = Now
        Do While (Now - started) * 86400 < 30
            If drv.IsElementPresent(By.ID("QuotesMenu")) Then Exit Sub
            drv.Wait 1000
            DoEvents
        Loop

        If tries = 3 Then Exit For

        drv.Get wsInput.Range("URL_2").value
        drv.Wait 3000
        If drv.IsElementPresent(By.ID("QuotesMenu")) Then Exit Sub

        If drv.IsElementPresent(By.ID("LoginControl_LoginNameTextBox")) Then
            EnterData drv, Keys, "LoginControl_LoginNameTextBox", wsInput.Range("USER_2").value, "ID"
            EnterData drv, Keys, "LoginControl_PasswordTextBox", wsInput.Range("PASS_2").value, "ID"
            ClickElement drv, "LoginControl_LoginLinkButton", "ID"
        End If
    Next tries

    Err.Clear
    ErrorText = ""
End Sub

' 24 Nov (Tony: driver 2 had no gender - "Tool was closing quote out
' instead of pointing out error ... and no mention of the true error").
' What driver n is missing for Verve, said before its page is filled:
' unattended it is the reason the quote stopped (True = stop); by hand a
' box says what to pick in the Verve window, then the tool carries on.
Public Function CrownVerveDriverGaps(ByVal n As Long, ByVal firstName As String, ByVal gender As String, _
                                     ByVal marital As String, ByVal dob As Variant) As Boolean
    Dim gaps As String, said As String

    If Len(Trim$(gender)) = 0 Or LCase$(Trim$(gender)) Like "select*" Then gaps = gaps & ", gender"
    If Len(Trim$(marital)) = 0 Or LCase$(Trim$(marital)) Like "select*" Then gaps = gaps & ", marital status"
    If IsEmpty(CrownDobDate(dob)) Then gaps = gaps & ", date of birth"   ' 9 Dec: not IsDate (follows the PC's region)
    If Len(gaps) = 0 Then Exit Function

    said = "Driver " & n & IIf(Len(Trim$(firstName)) > 0, " (" & Trim$(firstName) & ")", "") & _
           " has no " & Mid$(gaps, 3) & " on the quote request"

    If CrownUnattended Then
        CrownLastAlert = "Verve: " & said & " - add it on the website and send it back to quote"
        CrownVerveDriverGaps = True
        Exit Function
    End If

    If SmartMsgBox(said & "." & vbCrLf & vbCrLf & "Pick it on the Verve page that is open now (Driver " & n & _
                   "), then click OK and the tool carries on. Cancel stops here.", vbOKCancel, "Missing on the quote") <> vbOK Then
        CrownVerveDriverGaps = True
    End If
End Function

' A stop that names one of Verve's boxes by its page id ("..._InsName_Sex_D_I
' not found"), in words.
Public Function CrownVerveErrorWords(ByVal text As String) As String
    Dim names As Variant, words As Variant, k As Long, low As String

    CrownVerveErrorWords = text
    low = LCase$(text)
    If InStr(low, "not found") = 0 And InStr(low, "error loading") = 0 Then Exit Function

    names = Array("_sex_", "_maritalstatus_", "relationtopolicyholder", "_birthdate_", "_licensenumber_", "ratedexcluded", _
                  "licensestate", "addressstate", "_city", "personalphone", "vintextbox", "yearcombo", "quotesmenu", "imgpopup")
    words = Array("Gender", "Marital status", "Relationship to policyholder", "Date of birth", "DL number", "Rated / Excluded", _
                  "DL State", "State", "City", "Phone", "VIN", "Vehicle year", "Quotes menu (not signed in)", "the page loading")

    For k = 0 To UBound(names)
        If InStr(low, names(k)) > 0 Then
            CrownVerveErrorWords = "the " & words(k) & " box could not be filled on Verve's page" & _
                                   IIf(InStr(low, "_t1_") > 0 And k <= 6, " (a driver page)", "") & _
                                   " - check that answer on the quote request [" & Right$(text, 60) & "]"
            Exit Function
        End If
    Next k
End Function

' From the Coverages page to a price.
Private Function CrownVerveFinish(ByVal drv As ChromeDriver, ByRef down As String, _
                                  ByRef monthly As String, ByRef term As String) As String
    Dim page As String, was As String
    Dim pages As Long, same As Long
    Dim popup As String, said As String
    Dim planRetried As Boolean

    page = CrownVervePageText(drv)

    If InStr(1, page, ON_COVERAGES, vbTextCompare) = 0 Then
        ' FillVerve stopped somewhere earlier. Whatever it saw is the reason.
        CrownNotePage drv, "Verve: FillVerve did not reach the Coverages page"

        ' 18 Nov (Tony: "it didn't tell me the reason"): the alert was often
        ' just "Verve:" - the page's own error lines say what it wanted.
        said = CrownVervePageErrors(drv)

        ' 24 Nov (Tony: "none really tell me the issue" - "QuotesMenu not
        ' found", or just "- Verve"): where the browser was, in words, first.
        was = CrownVerveWhere(drv)

        If Len(said) > 0 Then
            CrownVerveFinish = "Verve: stopped before Coverages - " & was & " - Verve said: " & Left$(said, 160)
        ElseIf Len(Trim$(Replace(Replace(Replace(CrownLastAlert, "Verve", ""), ":", ""), "-", ""))) > 3 Then
            CrownVerveFinish = "Verve: stopped before Coverages - " & was & " - " & Left$(CrownVerveAlertWords(CrownLastAlert), 140)
        Else
            CrownVerveFinish = "Verve: stopped before Coverages - " & was & " (Verve gave no reason on screen; the page is on the QuoteLook sheet)"
        End If

        Exit Function
    End If

    ' Next, Next, Next until the pay plan table is on screen.
    Do While Not CrownVerveHasPlans(drv)
        pages = pages + 1

        If pages > VERVE_MOST_PAGES Then
            CrownNotePage drv, "Verve: pressed Next " & VERVE_MOST_PAGES & " times and the quote never showed"
            CrownVerveFinish = "Verve: the quote screen never came up - see the QuoteLook sheet"

            Exit Function
        End If

        page = CrownVervePageText(drv)

        ' The underwriting questions are always answered the same way. Any
        ' left blank are filled in; any already answered are left alone.
        If InStr(1, page, ON_QUESTIONS, vbTextCompare) > 0 Then CrownVerveAnswerQuestions drv

        ' The billing page: Direct Bill, 5 Pay 16.67% Down, Insured. These
        ' are what Verve puts there itself; only an empty box is filled.
        If InStr(1, page, ON_BILLING, vbTextCompare) > 0 Then CrownVerveBilling drv

        was = page

        ClickElement drv, "btnNext", "ID"
        CrownVerveSettle drv

        popup = CrownVerveTakeAlert(drv, False)

        If Len(popup) > 0 Then
            CrownNoteBlocker "Verve said (on Next): " & Left$(popup, 200)
        End If

        ' "(R-833) Please select a Pay Plan." - pick it again and press Next
        ' once more before giving up (22 Oct: Samuel Mims stopped here).
        ' "Please add a new card ..." means a card plan got chosen - same cure.
        If (InStr(1, CrownVerveError(drv), "Pay Plan", vbTextCompare) > 0 Or _
            InStr(1, CrownVerveError(drv), "card", vbTextCompare) > 0) And Not planRetried Then
            planRetried = True
            CrownVervePickPayPlan drv, True
            ClickElement drv, "btnNext", "ID"
            CrownVerveSettle drv
            CrownVerveTakeAlert drv, False
        End If

        ' A red error on the page means Verve refused to move on.
        If CrownVerveError(drv) <> "" Then
            CrownNotePage drv, "Verve: " & CrownVerveError(drv)
            CrownVerveFinish = "Verve: " & Left$(CrownVerveError(drv), 160)

            Exit Function
        End If

        If CrownVervePageText(drv) = was Then
            same = same + 1

            If same >= 2 Then
                CrownNotePage drv, "Verve: Next did nothing twice"
                CrownVerveFinish = "Verve: the page would not move on - see the QuoteLook sheet"

                Exit Function
            End If
        Else
            same = 0
        End If
    Loop

    ' The quote screen. Next once more asks Verve to run the MVR - or, for
    ' a customer whose MVR has already been run, warns that this is the
    ' final screen. That one is always cancelled: the quote on screen is
    ' then already the final one.
    If CrownVerveElement(drv, "btnSubmit") Then
        ClickElement drv, "btnSubmit", "ID"
    Else
        ClickElement drv, "btnNext", "ID"
    End If

    drv.Wait 1500
    popup = CrownVerveTakeAlert(drv, True)

    If InStr(1, popup, "MVR", vbTextCompare) > 0 Then
        ' Ordering it re-rates the quote. Wait for "Rating Successful" and
        ' the table to come back before reading anything.
        CrownVerveSettle drv
        CrownVerveWaitRated drv
        CrownNoteBlocker "Verve: MVR ordered"
    ElseIf Len(popup) > 0 Then
        CrownNoteBlocker "Verve said (on the quote screen): " & Left$(popup, 200)
    End If

    CrownVerveFinish = CrownVerveReadPlan(drv, down, monthly, term)
End Function


' 22 Nov (Tony: "yes please do the same for verve"). The View Quote page
' lists each vehicle's coverages in a Coverage / Limit / Premium table:
' Bodily Injury 25/50, Property Damage 25,000.00, UM/UIM BI "25/50 Added On",
' UM PD, Medical Payments, Comprehensive 500.00, Collision 500.00. Read with
' textContent, so a folded-up section is still read. Blank when not found.
Public Sub CrownVerveReadCover(ByVal drv As Object)
    Dim answer As String

    CrownVerveCover = Empty
    On Error Resume Next
    answer = CStr(drv.ExecuteScript( _
        "function t(x){return (x||'').replace(/\s+/g,' ').trim();}" & _
        "var o={bi:'',pd:'',mp:'',umb:'',ump:'',um:''},ded=[];" & _
        "[].slice.call(document.querySelectorAll('table')).forEach(function(tb){if(tb.querySelector('table'))return;" & _
        "var rows=[].slice.call(tb.rows),hi=-1,lims=[];" & _
        "for(var r=0;r<rows.length&&hi<0;r++){var cs=[].slice.call(rows[r].cells).map(function(c){return t(c.textContent);});" & _
        "if(cs.indexOf('Coverage')>=0&&cs.indexOf('Limit')>=0){hi=r;cs.forEach(function(x,i){if(x==='Limit')lims.push(i);});}}" & _
        "if(hi<0)return;var comp=[],coll=[];" & _
        "for(var r2=hi+1;r2<rows.length;r2++){var c2=[].slice.call(rows[r2].cells).map(function(c){return t(c.textContent);}),nm=(c2[0]||'').toLowerCase();" & _
        "lims.forEach(function(li,k){var v=t((c2[li]||'').replace(/\.00\b/g,''));if(!v)return;" & _
        "if(k===0){if(/^bodily injury/.test(nm)&&!o.bi)o.bi=v;else if(/^property damage/.test(nm)&&!o.pd)o.pd=v;" & _
        "else if(/^(um\/uim|um|uninsured)[^a-z]*(bi|bodily)/.test(nm)&&!o.umb){var m=v.match(/added|reduced/i);if(m)o.um=m[0].toLowerCase();o.umb=t(v.replace(/added on|added|reduced/ig,''));}" & _
        "else if(/^(um\/uim|um|uninsured)[^a-z]*(pd|property)/.test(nm)&&!o.ump)o.ump=v;else if(/medical/.test(nm)&&!o.mp)o.mp=v;}" & _
        "if(/^comprehensive/.test(nm))comp[k]=v;if(/^collision/.test(nm))coll[k]=v;});}" & _
        "lims.forEach(function(li,k){var nc=/not covered|rejected|excluded|declined/i,a=comp[k]||'',b=coll[k]||'',had=a||b;if(nc.test(a))a='';if(nc.test(b))b='';ded.push(a&&b?a+'/'+b:(a||b||(had?'Liability':'')));});});" & _
        "var nv=ded.length,mf=/not found in make model factor table/i.test(document.body.textContent||'');if(mf&&nv===1)ded[0]='Liability';" & _
        "while(ded.length<4)ded.push('');" & _
        "return [o.bi,o.pd,o.mp,o.umb,o.ump,o.um].concat(ded.slice(0,4)).join('|')+(mf&&nv>1?'|MF':'');"))
    Err.Clear
    On Error GoTo 0

    ' 11 Dec (Tony, Ashley 12770): a car Verve cannot find in its make/model table is
    ' rated liability only - comp/collision come back Not Covered. One car: that car
    ' is Liability (above). Several: flagged here to check by hand.
    If Right$(answer, 3) = "|MF" Then
        answer = Left$(answer, Len(answer) - 3)
        CrownNoteBlocker "Verve: a vehicle is not in Verve's make/model table - its comprehensive/collision may be Not Covered. Check the coverage on the website."
    End If
    If InStr(answer, "|") > 0 Then CrownVerveCover = Split(answer, "|")
    CrownNoteBlocker "Verve coverage on the View Quote page: " & answer
End Sub

' Read the one pay plan off the table.
Private Function CrownVerveReadPlan(ByVal drv As ChromeDriver, ByRef down As String, _
                                    ByRef monthly As String, ByRef term As String) As String
    Dim rows As String
    Dim lines() As String, cells() As String
    Dim i As Long, c As Long, at As Long
    Dim messages As String

    CrownVerveDirectDown = ""
    CrownVerveDirectMonthly = ""
    CrownVerveFirstDue = ""
    CrownVerveDirectFirstDue = ""

    rows = CrownVervePlanRows(drv)
    CrownVerveReadCover drv   ' 22 Nov: the coverages under the plans, for the customer's quote page
    CrownCoverQuoteNo CrownVerveCover, CrownLabelValue(drv, "Quote Number")   ' and Verve's quote number (QGAH...)

    ' The two other plans, quietly - they never decide the result either.
    CrownVervePlanFigures rows, VERVE_PLAN_2, CrownVerveAuto2Down, CrownVerveAuto2Monthly, CrownVerveAuto2FirstDue
    CrownVervePlanFigures rows, VERVE_DIRECT_PLAN_2, CrownVerveDirect2Down, CrownVerveDirect2Monthly, CrownVerveDirect2FirstDue

    ' The direct bill row first, quietly - it never decides the result.
    lines = Split(rows, vbLf)

    For i = LBound(lines) To UBound(lines)
        cells = Split(lines(i), vbTab)

        For c = LBound(cells) To UBound(cells)
            If StrComp(CrownVerveFlat(cells(c)), CrownVerveFlat(VERVE_DIRECT_PLAN), vbTextCompare) = 0 Then
                If UBound(cells) >= c + 5 Then
                    CrownVerveDirectDown = CrownPlainMoney(cells(c + 1))
                    CrownVerveDirectMonthly = CrownPlainMoney(cells(c + 5))
                    If UBound(cells) >= c + 6 Then CrownVerveDirectFirstDue = Trim$(cells(c + 6))
                End If

                Exit For
            End If
        Next c

        If Len(CrownVerveDirectDown) > 0 Then Exit For
    Next i

    If Len(rows) = 0 Then
        CrownNotePage drv, "Verve: no pay plan table after the MVR"
        CrownVerveReadPlan = "Verve: the pay plan table was not there to read - see the QuoteLook sheet"

        Exit Function
    End If

    lines = Split(rows, vbLf)

    For i = LBound(lines) To UBound(lines)
        cells = Split(lines(i), vbTab)
        at = -1

        For c = LBound(cells) To UBound(cells)
            If StrComp(CrownVerveFlat(cells(c)), CrownVerveFlat(VERVE_PLAN), vbTextCompare) = 0 Then
                at = c

                Exit For
            End If
        Next c

        ' Description, Down Payment, # of Installments, Installment Amount,
        ' Installment Charge, Total Amount of Installment, Due Date - so
        ' counted from the description, whatever comes before it.
        If at >= 0 And UBound(cells) >= at + 5 Then
            down = CrownPlainMoney(cells(at + 1))
            monthly = CrownPlainMoney(cells(at + 5))
            If UBound(cells) >= at + 6 Then CrownVerveFirstDue = Trim$(cells(at + 6))

            If Len(down) > 0 Or Len(monthly) > 0 Then term = "6 months"

            messages = CrownVerveMessages(drv)

            CrownVerveReadPlan = "Verve: " & VERVE_PLAN & " - down " & down & ", " & _
                                 Trim$(cells(at + 2)) & " payments of " & monthly & _
                                 IIf(Len(messages) > 0, " (" & Left$(messages, 120) & ")", "")

            Exit Function
        End If
    Next i

    messages = CrownVerveMessages(drv)
    CrownNotePage drv, "Verve: no '" & VERVE_PLAN & "' row in the pay plans"
    CrownVerveReadPlan = "Verve: no """ & VERVE_PLAN & """ row in the pay plans" & _
                         IIf(Len(messages) > 0, " - Verve said: " & Left$(messages, 140), "")
End Function


' ---------------------------------------------------------- first page

' Verve's first page (name, zip, email, phone) - wait until it has gone,
' clearing whatever stands in the way.
'
' FillVerve pressed Continue, looked ONCE for the "existing client"
' pop-up, then waited for the page (QACMainDiv) to go. When that pop-up
' came a moment later than the one look, nothing pressed New Client and
' the page never moved: "QACMainDiv not found". This keeps looking for as
' long as it waits.
'
' False, with the reason in CrownLastAlert and the page on QuoteLook,
' when Verve shows an error or the page is still there after 90 seconds.
Public Function CrownVervePastFirstPage(ByVal drv As Object) As Boolean
    Dim started As Date
    Dim answer As String
    Dim clicks As Long

    started = Now

    Do
        On Error Resume Next
        answer = ""
        answer = drv.ExecuteScript( _
            "var b=document.querySelectorAll('[id$=""NewClientButton_CD""],[id$=""NewClientButton""]');" & _
            "for(var i=0;i<b.length;i++){if(b[i].getClientRects().length)return 'new:'+b[i].id;}" & _
            "var nb=[].slice.call(document.querySelectorAll('input[type=button],input[type=submit],button,a,div,span,td')).filter(function(x){" & _
            "return x.getClientRects().length&&((x.value||'')+' '+(x.innerText||'')).replace(/\s+/g,' ').trim().toLowerCase()==='new client'&&!x.querySelector('input,button');});" & _
            "nb.sort(function(a,b){return (/NewClient/i.test(b.id)?2:(b.id?1:0))-(/NewClient/i.test(a.id)?2:(a.id?1:0));});" & _
            "if(nb.length){var o=document.querySelectorAll('[data-crown-nc]');for(var q=0;q<o.length;q++)o[q].removeAttribute('data-crown-nc');" & _
            "nb[0].setAttribute('data-crown-nc','1');return 'newtext';}" & _
            "if(document.querySelector('[id*=PolicyHolderAddressControl]'))return 'gone';" & _
            "var e=document.querySelectorAll('.ErrorMessage'),t=[];" & _
            "for(var j=0;j<e.length;j++){if(e[j].getClientRects().length){" & _
            "var s=(e[j].innerText||'').replace(/\s+/g,' ').trim();if(s)t.push(s);}}" & _
            "if(t.length)return 'error:'+t.join(' | ');" & _
            "return 'wait';")
        If Err.Number <> 0 Then answer = "wait"
        Err.Clear
        On Error GoTo 0

        If answer = "gone" Then
            CrownVervePastFirstPage = True

            Exit Function
        End If

        If Left$(answer, 4) = "new:" Or answer = "newtext" Then
            clicks = clicks + 1

            If clicks > 3 Then
                CrownNotePage drv, "Verve: pressed New Client 3 times and the first page is still there"
                CrownLastAlert = "Verve: the existing-client pop-up kept coming back"

                Exit Function
            End If

            CrownNoteBlocker "Verve: existing-client pop-up - pressed New Client"

            ' A real click (Selenium), not a script click: Verve's buttons only
            ' answer a real mouse press (2 Nov - the script click did nothing).
            On Error Resume Next
            If answer = "newtext" Then
                drv.FindElementByCss("[data-crown-nc]").Click
            Else
                drv.FindElementById(Mid$(answer, 5)).Click
            End If
            Err.Clear
            On Error GoTo 0

            drv.Wait 2500
        ElseIf Left$(answer, 6) = "error:" Then
            CrownNotePage drv, "Verve first page: " & Mid$(answer, 7)
            CrownLastAlert = "Verve: " & Left$(Mid$(answer, 7), 140)

            Exit Function
        Else
            drv.Wait 1500
        End If

        DoEvents
    Loop While (Now - started) * 86400 < 90

    CrownNotePage drv, "Verve: the first page did not move on after Continue"
    CrownLastAlert = "Verve: the first page did not move on after Continue - QuoteLook has what was on screen"
End Function


' ---------------------------------------------------------------- page

' The words on the page, squashed to one line, for telling pages apart.
Private Function CrownVervePageText(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVervePageText = drv.ExecuteScript( _
        "return ((document.body&&document.body.innerText)||'').replace(/\s+/g,' ').substring(0,20000);")
End Function

Private Function CrownVerveElement(ByVal drv As ChromeDriver, ByVal id As String) As Boolean
    Dim found As Variant

    On Error Resume Next
    found = drv.ExecuteScript("var e=document.getElementById(arguments[0]);" & _
                              "return !!(e&&e.getClientRects().length);", id)
    CrownVerveElement = (found = True)
End Function

' Down, instalment and next due date of the row whose description is
' exactly this plan (CrownVerveFlat on both sides); "" for each when the
' table does not have it.
Private Sub CrownVervePlanFigures(ByVal rows As String, ByVal plan As String, _
                                  ByRef down As String, ByRef monthly As String, ByRef firstDue As String)
    Dim lines() As String, cells() As String, i As Long, c As Long

    down = "": monthly = "": firstDue = ""
    If Len(rows) = 0 Then Exit Sub

    lines = Split(rows, vbLf)

    For i = LBound(lines) To UBound(lines)
        cells = Split(lines(i), vbTab)

        For c = LBound(cells) To UBound(cells)
            If StrComp(CrownVerveFlat(cells(c)), CrownVerveFlat(plan), vbTextCompare) = 0 Then
                If UBound(cells) >= c + 5 Then
                    down = CrownPlainMoney(cells(c + 1))
                    monthly = CrownPlainMoney(cells(c + 5))
                    If UBound(cells) >= c + 6 Then firstDue = Trim$(cells(c + 6))
                End If

                Exit Sub
            End If
        Next c
    Next i
End Sub

' Every row of the pay plan table, cells separated by tabs.
Private Function CrownVervePlanRows(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVervePlanRows = drv.ExecuteScript( _
        "var r=document.querySelectorAll(""tr[id*='BillingPayplanPreviewGridView'][id*='DXDataRow']"");" & _
        "var out=[];for(var i=0;i<r.length;i++){var t=[];" & _
        "for(var j=0;j<r[i].cells.length;j++){t.push((r[i].cells[j].innerText||'')" & _
        ".replace(/\s+/g,' ').trim());}out.push(t.join(String.fromCharCode(9)));}" & _
        "return out.join(String.fromCharCode(10));")
End Function

Private Function CrownVerveHasPlans(ByVal drv As ChromeDriver) As Boolean
    CrownVerveHasPlans = (Len(CrownVervePlanRows(drv)) > 0)
End Function

' The MESSAGES box at the top of the quote ("Rating Successful.", "MVR
' report received", or the reason it would not rate).
Private Function CrownVerveMessages(ByVal drv As ChromeDriver) As String
    Dim text As String

    text = CrownVervePageText(drv)

    If InStr(1, text, "MESSAGES", vbBinaryCompare) = 0 Then Exit Function

    text = Mid$(text, InStr(1, text, "MESSAGES", vbBinaryCompare) + 8)

    If InStr(1, text, "General Information", vbTextCompare) > 0 Then
        text = Left$(text, InStr(1, text, "General Information", vbTextCompare) - 1)
    End If

    text = Replace(text, "Continue", "")
    CrownVerveMessages = Trim$(Left$(text, 400))
End Function

' Verve's red error text, if any is showing.
Private Function CrownVerveError(ByVal drv As ChromeDriver) As String
    On Error Resume Next
    CrownVerveError = drv.ExecuteScript( _
        "var e=document.querySelectorAll('.ErrorMessage'),t=[];" & _
        "for(var i=0;i<e.length;i++){if(e[i].getClientRects().length){" & _
        "var s=(e[i].innerText||'').replace(/\s+/g,' ').trim();if(s)t.push(s);}}" & _
        "return t.join(' | ');")
End Function

' Wait for Verve's "loading" cover to go.
Private Sub CrownVerveSettle(ByVal drv As ChromeDriver)
    Dim t0 As Double
    Dim showing As Variant

    t0 = Timer

    Do
        drv.Wait 400
        DoEvents

        On Error Resume Next
        showing = drv.ExecuteScript( _
            "var p=document.querySelectorAll(""#pnlPopup,#imgPopup"");" & _
            "for(var i=0;i<p.length;i++){if(p[i].getClientRects().length&&" & _
            "getComputedStyle(p[i]).display!=='none')return true;}return false;")
        If Err.Number <> 0 Then showing = False   ' an alert is up - let the caller take it
        Err.Clear
        On Error GoTo 0

        If showing <> True Then Exit Do
    Loop While Timer - t0 < 60 And Timer >= t0

    drv.Wait 500
End Sub

' After the MVR: wait until the page says it rated and the table is back.
Private Sub CrownVerveWaitRated(ByVal drv As ChromeDriver)
    Dim t0 As Double
    Dim text As String

    t0 = Timer

    Do
        drv.Wait 1000
        DoEvents

        CrownVerveTakeAlert drv, True
        text = CrownVervePageText(drv)

        If InStr(1, text, "Rating Successful", vbTextCompare) > 0 And CrownVerveHasPlans(drv) Then Exit Do
    Loop While Timer - t0 < 90 And Timer >= t0
End Sub


' ------------------------------------------------------------- pop-ups

' Take whatever pop-up is up and say what it said.
'
' "Ordering MVR. Click OK to continue." - OK.
' "This is the final quote screen ..." - Cancel. His words: "it never
' wants to do that".
' Anything else - Cancel too. Pressing OK on a Verve pop-up nobody has
' read could bind a policy; Cancel at worst leaves the quote unfinished.
Private Function CrownVerveTakeAlert(ByVal drv As ChromeDriver, ByVal onQuote As Boolean) As String
    Dim text As String

    On Error Resume Next
    text = drv.SwitchToAlert(500).text

    If Err.Number <> 0 Then
        Err.Clear

        Exit Function
    End If

    If InStr(1, text, "Ordering MVR", vbTextCompare) > 0 _
       Or InStr(1, text, "re-rate", vbTextCompare) > 0 Then
        drv.SwitchToAlert.Accept
    Else
        drv.SwitchToAlert.Dismiss
    End If

    Err.Clear
    On Error GoTo 0

    CrownVerveTakeAlert = Trim$(text)
End Function


' ------------------------------------------------- questions and billing

' Answer any underwriting question left blank: Yes to "are all residents
' ... listed" and "are you aware that no coverage is afforded ...", No to
' everything else - as on his screenshot.
'
' A question Verve has already answered is not touched.
Private Sub CrownVerveAnswerQuestions(ByVal drv As ChromeDriver)
    Dim done As Variant

    On Error Resume Next
    done = drv.ExecuteScript( _
        "var r=document.querySelectorAll('input[type=radio]'),g={},n=0;" & _
        "for(var i=0;i<r.length;i++){var k=r[i].name||r[i].id;(g[k]=g[k]||[]).push(r[i]);}" & _
        "for(var k in g){var b=g[k];if(b.length!==2)continue;" & _
        "if(b[0].checked||b[1].checked)continue;" & _
        "var row=b[0].closest('tr')||b[0].parentNode;" & _
        "var q=((row&&row.innerText)||'');" & _
        "var yes=/all residents of the household|no coverage is afforded/i.test(q);" & _
        "(yes?b[0]:b[1]).click();n++;}" & _
        "return n;")
    On Error GoTo 0

    If CLng(Val(CStr(done))) > 0 Then
        CrownNoteBlocker "Verve: answered " & done & " blank underwriting question(s)"
    End If
End Sub

' Leave the billing page as Verve fills it unless something is blank, and
' say so rather than guess - the pay plan read at the end is found by its
' name, whichever plan is selected here.
Private Sub CrownVerveBilling(ByVal drv As ChromeDriver)
    Dim blank As Variant

    ' Sometimes Verve leaves the Pay Plan empty and Next answers
    ' "(R-833) Please select a Pay Plan." - pick ours.
    CrownVervePickPayPlan drv, False

    On Error Resume Next
    blank = drv.ExecuteScript( _
        "var t=document.querySelectorAll('input[id$=""_I""]'),n=0;" & _
        "for(var i=0;i<t.length;i++){if(t[i].id.indexOf('Lookup')>=0)continue;" & _
        "if(t[i].getClientRects().length&&!t[i].value)n++;}" & _
        "return n;")
    On Error GoTo 0

    If CLng(Val(CStr(blank))) > 0 Then
        CrownNotePage drv, "Verve: the Billing page had " & blank & " empty box(es)"
    End If
End Sub


' The Pay Plan list on the billing page, when it is empty (or always,
' when force is set after Verve has said "Please select a Pay Plan").
' The plan SELECTED here is the Direct Bill 16.67% one - his words:
' "select payment plan direct bill pay 16.67%". The CC plan (VERVE_PLAN)
' is only the row READ off the quote table afterwards; choosing it here
' makes Verve ask for a card (22 Oct, Samuel Mims).
' The box is found by its id OR by the "Pay Plan" label beside it. The
' plan is chosen through Verve's own list control first (the reliable
' way on its DevExpress pages), then by clicking the row, then by typing.
Private Sub CrownVervePickPayPlan(ByVal drv As ChromeDriver, Optional ByVal force As Boolean = False)
    Dim box As String, row As String, boxNow As String
    Dim Keys As New Selenium.Keys

    On Error Resume Next
    box = CStr(drv.ExecuteScript( _
        "var force=arguments[0]==='1';var vis=function(e){return !!e.getClientRects().length;};" & _
        "var cands=[].slice.call(document.querySelectorAll('input[id$=""_I""]')).filter(function(e){return /pay_?plan/i.test(e.id)&&vis(e);});" & _
        "if(!cands.length){[].slice.call(document.querySelectorAll('td,span,label,div')).forEach(function(l){" & _
        "if(cands.length||l.children.length>2)return;if(!/^\s*\*?\s*pay\s*plan\s*:?\s*\*?\s*$/i.test(l.innerText||''))return;" & _
        "var tr=l.closest('tr')||l.parentNode;var i=tr&&[].slice.call(tr.querySelectorAll('input[id$=""_I""]')).filter(vis)[0];if(i)cands.push(i);});}" & _
        "var e=cands[0];if(!e)return '';var v=(e.value||'').trim();" & _
        "if(!force&&v&&!/^(select|-+|none)$/i.test(v))return '';return e.id;", IIf(force, "1", "0")))
    If Err.Number <> 0 Then box = ""
    Err.Clear

    If Len(box) = 0 Then
        On Error GoTo 0
        If force Then CrownNoteBlocker "Verve billing: Verve asked for a Pay Plan but no Pay Plan box could be found"

        Exit Sub
    End If

    ' 1. Verve's own list control.
    row = CStr(drv.ExecuteScript( _
        "function f(s){return (s||'').replace(/\s+/g,' ').trim().toLowerCase();}" & _
        "var name=arguments[0].replace(/_I$/,''),c=null;" & _
        "try{c=(window.ASPx&&ASPx.GetControlCollection&&ASPx.GetControlCollection().Get(name))||window[name]||null;}catch(x){}" & _
        "function sc(t){if(t.indexOf('16.67')<0)return -1;var n=1;if(!/\bcc\b|card|credit/.test(t))n+=4;if(/direct|bill/.test(t))n+=2;return n;}" & _
        "if(!c||!c.GetItemCount)return '';var best=-1,bs=-1;" & _
        "for(var i=0;i<c.GetItemCount();i++){var v=sc(f(c.GetItem(i).text));if(v>bs){bs=v;best=i;}}" & _
        "if(best<0)return 'control: no 16.67 plan';c.SetSelectedIndex(best);" & _
        "try{if(c.RaiseSelectedIndexChanged)c.RaiseSelectedIndexChanged(true);}catch(x){}" & _
        "try{if(c.RaiseValueChangedEvent)c.RaiseValueChangedEvent();}catch(x){}" & _
        "return 'control ok '+f(c.GetItem(best).text);", box))
    If Err.Number <> 0 Then row = ""
    Err.Clear
    drv.Wait 1200

    ' 2. Open the list and click the row.
    If Left$(row, 10) <> "control ok" Then
        drv.FindElementById(box).Click
        drv.Wait 700

        row = CStr(drv.ExecuteScript( _
            "function f(s){return (s||'').replace(/\s+/g,' ').trim().toLowerCase();}" & _
            "var list=document.getElementById(arguments[0].replace(/_I$/,'_DDD_L_LBT'));" & _
            "function sc(t){if(t.indexOf('16.67')<0)return -1;var n=1;if(!/\bcc\b|card|credit/.test(t))n+=4;if(/direct|bill/.test(t))n+=2;return n;}" & _
            "if(!list)return 'no list';var best=null,bs=-1;" & _
            "var r=list.querySelectorAll('tr');" & _
            "for(var i=0;i<r.length;i++){var v=sc(f(r[i].innerText));if(v>bs){bs=v;best=r[i];}}" & _
            "if(!best)return 'no 16.67 plan';" & _
            "var c=best.querySelector('td')||best;c.click();return 'ok '+f(best.innerText);", box))
        If Err.Number <> 0 Then row = "error: " & Err.Description
        Err.Clear
        drv.Wait 800
    End If

    boxNow = CStr(drv.FindElementById(box).Value)
    Err.Clear

    ' 3. Still empty: type it, the way a person would.
    If InStr(1, boxNow, "16.67", vbTextCompare) = 0 Or InStr(1, boxNow, "CC", vbBinaryCompare) > 0 Then
        drv.FindElementById(box).Clear
        drv.FindElementById(box).SendKeys "5 Pay 16.67"
        drv.Wait 900
        drv.FindElementById(box).SendKeys Keys.Enter
        drv.Wait 1200
        boxNow = CStr(drv.FindElementById(box).Value)
        row = row & " / typed"
        Err.Clear
    End If
    On Error GoTo 0

    CrownNoteBlocker "Verve billing: Pay Plan " & IIf(force, "(asked for again)", "was empty") & " - " & row & " (box now: " & boxNow & ")"
End Sub


' ------------------------------------------------------------- helpers

Private Function CrownVerveFlat(ByVal text As String) As String
    text = Replace(text, Chr$(160), " ")

    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop

    CrownVerveFlat = Trim$(text)
End Function

' "$1,234.56" -> "1234.56"
Private Function CrownPlainMoney(ByVal value As String) As String
    Dim i As Long, ch As String, out As String

    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)

        If (ch >= "0" And ch <= "9") Or ch = "." Then out = out & ch
    Next i

    If IsNumeric(out) Then CrownPlainMoney = out
End Function
