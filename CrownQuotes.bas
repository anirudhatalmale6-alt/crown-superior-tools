Attribute VB_Name = "CrownQuotes"
Option Explicit

' =====================================================================
' Crown Superior - quotes into the tool
' ---------------------------------------------------------------------
' Two ways in, both ending where you already work:
'
'   CrownFetchNewQuotes    the website's own quotes, only the ones that
'                          have come in since the last fetch
'   CrownImportQuoteFile   a Quotes sheet saved as a csv, picked by hand,
'                          for when you would rather do it the old way
'
' And one on the way out:
'
'   CrownSendQuote         the quote you have just worked out, sent back to
'                          the website and the Google sheet
'
' Neither of them does the placing. Both write a file in the layout the
' website's quote export already has, and then hand it to your own
' ImportquoteToAlloutputsheet, which fills Output, and to
' RetrieveDataByRowNumber, which brings a row onto Edit Data. Your 145
' column mappings are the ones doing the work in both cases - there is no
' second copy of them in here to drift out of step with the first.
' =====================================================================

' The sheet the picked file is expected to look like - the Quotes tab,
' the one the chatbot writes into.
Private Const QUOTE_SHEET_FIRST As String = "saved_at"

' Where the website's quote number lands once your own import has placed
' it - m54 sends SubmissionId to this column. It is what tells a quote
' already on the list from a new one.
Private Const QUOTE_ID_HEADING As String = "Submitter's User ID"

' What a cancelled input box looks like, told apart from an empty one.
'
' Pressing Cancel and leaving the box empty both hand back "", so without
' something to tell them apart a cancelled quote carries on to the next
' question instead of stopping.
'
' Declared up here because a module-level Const has to live in the
' declarations section - one sitting after a procedure will not compile.
Private Const CANCELLED As String = vbNullChar

' How many quotes one fetch asks for.
'
' Two hundred is already about two megabytes of text coming back, so
' this is not raised lightly. The website hands back the OLDEST unseen
' ones first, which is what lets several runs work through a backlog
' without leaving a gap behind them.
Private Const FETCH_BATCH As Long = 200


' ---------------------------------------------------------------------
' 1. The website's quotes, only what is new
' ---------------------------------------------------------------------

' The button. Everything it does is in CrownFetchReport; this only
' decides that a person is watching and so a box is worth showing.
Public Sub CrownFetchNewQuotes()
    MsgBox CrownFetchReport(), vbInformation, "Crown Superior"
End Sub


' Bring in whatever the website has that the workbook has not seen.
'
' Says nothing on screen - everything comes back as text, and the caller
' decides whether a person is there to read it. That is what lets the
' unattended runner call it: a message box at 2am is a run that is still
' stopped in the morning.
'
' @return what happened, in the words the box used to use
Public Function CrownFetchReport() As String
    Dim csv As String, path As String, kept As String
    Dim lines() As String
    Dim highest As Long, since As Long
    Dim brought As Long
    Dim saved As Boolean
    Dim nextTime As String

    since = CrownLastQuoteId()

    csv = CrownPost(CrownBody("quotecsv") & "&limit=" & FETCH_BATCH & "&since_id=" & since)

    If Len(csv) = 0 Then
        CrownFetchReport = "The website did not answer. Nothing has changed." & vbCrLf & _
                           "If it stays like this, use CrownImportQuoteFile and pick a file instead."
        Exit Function
    End If

    If Left$(csv, 5) = "error" Then
        CrownFetchReport = "The website answered: " & csv
        Exit Function
    End If

    lines = Split(Replace(csv, vbCrLf, vbLf), vbLf)
    brought = CrownCountRows(lines)

    If brought = 0 Then
        CrownFetchReport = "No new quotes since the last fetch. " & _
                           "The last one brought in was number " & since & "."
        Exit Function
    End If

    highest = CrownHighestId(lines)
    path = CrownWriteTemp(csv, "crown-quotes-")

    CrownHandToTool path

    kept = CrownKeepThem()

    ' Only remember the number if they actually landed. Saved regardless,
    ' a failure in the middle of the placing would skip those quotes for
    ' good and nothing would ever say so.
    If InStr(1, kept, "NOT added") = 0 And highest > since Then
        CrownSaveLastQuoteId highest
        saved = True
    End If

    ' Say what was actually remembered, not what would have been. The old
    ' wording promised "next time this will start from 12303" on a run
    ' where the number had deliberately NOT been saved, which reads as
    ' though those quotes had been swallowed.
    If saved Then
        nextTime = "Next time this will start from quote number " & highest & "."

        ' A full batch almost always means more are waiting. Saying so
        ' beats leaving him to guess whether one run was enough.
        If brought >= FETCH_BATCH Then
            nextTime = nextTime & vbCrLf & vbCrLf & _
                       "That is a full batch of " & FETCH_BATCH & ", so there are probably " & _
                       "more waiting. Run CrownFetchNewQuotes again until it says there are none."
        End If
    Else
        nextTime = "Nothing was remembered, so the same quotes will come again next time. " & _
                   "The last one on record is still number " & since & "."
    End If

    CrownFetchReport = brought & " new quote(s) brought in." & vbCrLf & _
                       kept & vbCrLf & _
                       "Edit Data is showing the row you had open." & vbCrLf & vbCrLf & _
                       nextTime
End Function

' The last quote number brought in, remembered in the workbook itself so
' it survives closing it.
Private Function CrownLastQuoteId() As Long
    Dim nm As Object
    Dim value As String

    On Error Resume Next
    Set nm = ThisWorkbook.Names("CrownLastQuoteId")
    On Error GoTo 0

    If nm Is Nothing Then Exit Function

    value = nm.RefersTo
    If Left$(value, 1) = "=" Then value = Mid$(value, 2)
    value = Replace(value, """", "")

    If IsNumeric(value) Then CrownLastQuoteId = CLng(Val(value))
End Function

Private Sub CrownSaveLastQuoteId(ByVal id As Long)
    On Error Resume Next
    ThisWorkbook.Names("CrownLastQuoteId").Delete
    On Error GoTo 0

    ThisWorkbook.Names.Add Name:="CrownLastQuoteId", _
                           RefersTo:="=""" & CStr(id) & """", Visible:=False
End Sub

' How many quotes are in what came back - the header line is not one.
' How many quotes are in the csv.
'
' NOT how many lines. A csv field holding an address or a note contains
' newlines of its own, so one quote can span five lines - which is how
' 200 quotes were reported as 997 and made a working import look like it
' had lost most of them.
'
' The first column is always the quote number, so a line that begins with
' digits and a comma starts a new record and everything else belongs to
' the one above it.
Private Function CrownCountRows(ByRef lines() As String) As Long
    Dim i As Long

    For i = 1 To UBound(lines)
        If CrownStartsARecord(lines(i)) Then CrownCountRows = CrownCountRows + 1
    Next i
End Function


' Does this line begin a quote, or is it the middle of one?
'
' A number and a comma is not enough on its own. A wrapped address
' line reading   30094, Conyers" ,note   passes that test, and the
' high-water mark takes the LARGEST number it sees - so one zip code
' at the start of a wrapped line would set the last-seen quote to
' 30094 and skip every real quote until the numbering caught up.
'
' Found by testing the rule, not by reading it.
'
' So both of the first two columns have to look right: the quote
' number, then DateSubmitted, which always begins yyyy-.
Private Function CrownStartsARecord(ByVal line As String) As Boolean
    Dim first As Long, second As Long
    Dim head As String, stamp As String
    Dim i As Long

    first = InStr(1, line, ",")
    If first < 2 Then Exit Function

    head = Trim$(Left$(line, first - 1))
    ' Every field comes back quoted - the first one is "12303", not
    ' 12303 - so the quotes come off before anything is judged. The
    ' first version of this rule missed that and called every line a
    ' continuation, which would have reported 0 new quotes and
    ' stopped the import dead.
    head = Replace(head, Chr$(34), "")
    If Len(head) = 0 Then Exit Function

    For i = 1 To Len(head)
        If Mid$(head, i, 1) < "0" Or Mid$(head, i, 1) > "9" Then Exit Function
    Next i

    second = InStr(first + 1, line, ",")
    If second = 0 Then second = Len(line) + 1

    stamp = Trim$(Mid$(line, first + 1, second - first - 1))
    stamp = Replace(stamp, """", "")

    If Len(stamp) < 5 Then Exit Function
    If Mid$(stamp, 5, 1) <> "-" Then Exit Function

    For i = 1 To 4
        If Mid$(stamp, i, 1) < "0" Or Mid$(stamp, i, 1) > "9" Then Exit Function
    Next i

    CrownStartsARecord = True
End Function

' The biggest quote number in what came back. Column A is the number.
Private Function CrownHighestId(ByRef lines() As String) As Long
    Dim parts() As String
    Dim i As Long, id As Long

    ' Only the lines that start a record. A continuation line happens to
    ' read as 0 today, but a note beginning with a long number would not,
    ' and that would move the high-water mark past quotes never seen.
    For i = 1 To UBound(lines)
        If CrownStartsARecord(lines(i)) Then
            parts = CrownSplitCsvLine(lines(i))

            If UBound(parts) >= 0 Then
                id = CLng(Val(parts(0)))
                If id > CrownHighestId Then CrownHighestId = id
            End If
        End If
    Next i
End Function


' Start again from an older quote.
'
' CrownFetchNewQuotes counts forward from the last one it brought in, which
' is what stops it fetching the same quotes twice. If you ever need the
' older ones back - a sheet rebuilt, or something missed - this is how you
' tell it where to start. The next fetch brings in everything after the
' number you give it.
Public Sub CrownFetchQuotesFrom()
    Dim answer As String
    Dim since As Long

    since = CrownLastQuoteId()

    answer = InputBox( _
        "The next fetch will bring in quotes NEWER than this number." & vbCrLf & vbCrLf & _
        "It is " & since & " at the moment." & vbCrLf & _
        "Put in a lower number to pick up older quotes, or 0 for all of them." & vbCrLf & vbCrLf & _
        "Nothing is fetched now - run CrownFetchNewQuotes afterwards.", _
        "Crown Superior", CStr(since))

    If Len(Trim$(answer)) = 0 Then Exit Sub

    If Not IsNumeric(answer) Then
        MsgBox "That is not a quote number.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    CrownSaveLastQuoteId CLng(Val(answer))

    MsgBox "Set to " & CLng(Val(answer)) & "." & vbCrLf & vbCrLf & _
           "Run CrownFetchNewQuotes and it will bring in everything after that." & vbCrLf & _
           "Anything already on Crown Quote List is recognised and not added twice.", _
           vbInformation, "Crown Superior"
End Sub


' Which headings line up, and which do not.
'
' Run this whenever you like - it reads only, copies nothing, changes
' nothing.
'
' It used to compare column 1 against column 1, column 2 against column
' 2, and so on. That was right when the copy went across by position.
' The copy matches on the heading NAME now, so where a column sits no
' longer matters at all, and comparing by position would have had him
' renaming things that were already working perfectly.
'
' Spacing does not matter either - "Driver  3 JOB TITLE" and
' "Driver 3 JOB TITLE" are the same column. Only the words.
Public Sub CrownCompareQuoteHeadings()
    Dim output As Worksheet, list As Worksheet, out As Worksheet
    Dim outCols As Long, listCols As Long, c As Long, row As Long
    Dim heading As String
    Dim matched As Long, missing As Long, spare As Long

    On Error Resume Next
    Set output = ThisWorkbook.Sheets("Output")
    Set list = ThisWorkbook.Sheets("Crown Quote List")
    On Error GoTo 0

    If output Is Nothing Or list Is Nothing Then
        MsgBox "This needs both the Output and Crown Quote List sheets.", _
               vbExclamation, "Crown Superior"

        Exit Sub
    End If

    outCols = output.Cells(1, output.Columns.Count).End(xlToLeft).Column
    listCols = list.Cells(1, list.Columns.Count).End(xlToLeft).Column

    If outCols < 1 Or listCols < 1 Then
        MsgBox "One of the two sheets has no headings on it. Run " & _
               "CrownFetchNewQuotes once and try again.", vbExclamation, "Crown Superior"

        Exit Sub
    End If

    Set out = CrownSheet("Quote Headings")
    out.Cells.ClearContents
    ' Four columns: each heading with where it is, so he can go straight
    ' to it on the sheet instead of scrolling for it.
    out.Range("A1:D1").value = Array( _
        "On CROWN QUOTE LIST but the website never fills it", "Where on Crown Quote List", _
        "The WEBSITE sends it but the list has nowhere to put it", "Where on Output")
    out.Columns(1).ColumnWidth = 44
    out.Columns(2).ColumnWidth = 22
    out.Columns(3).ColumnWidth = 44
    out.Columns(4).ColumnWidth = 22
    out.Rows(1).Font.Bold = True

    ' Columns on his list that nothing will ever fill.
    row = 1

    For c = 1 To listCols
        heading = Trim$(CStr(list.Cells(1, c).value))

        If Len(heading) > 0 Then
            If CrownColumnNamed(output, outCols, heading) = 0 Then
                row = row + 1
                out.Cells(row, 1).value = heading
                out.Cells(row, 2).value = "column " & CrownColumnLetter(list, c) & " (" & c & ")"
                missing = missing + 1
            Else
                matched = matched + 1
            End If
        End If
    Next c

    ' Columns the website sends that have nowhere to go.
    row = 1

    For c = 1 To outCols
        heading = Trim$(CStr(output.Cells(1, c).value))

        If Len(heading) > 0 Then
            If CrownColumnNamed(list, listCols, heading) = 0 Then
                row = row + 1
                out.Cells(row, 3).value = heading
                out.Cells(row, 4).value = "column " & CrownColumnLetter(output, c) & " (" & c & ")"
                spare = spare + 1
            End If
        End If
    Next c

    out.Activate
    out.Range("A1").Select

    If missing = 0 And spare = 0 Then
        MsgBox matched & " heading(s) line up and every one of them is copied." & vbCrLf & _
               vbCrLf & "Nothing is out of step.", vbInformation, "Crown Superior"

        Exit Sub
    End If

    MsgBox matched & " heading(s) line up and are copied." & vbCrLf & vbCrLf & _
           missing & " column(s) on Crown Quote List get nothing from the website." & vbCrLf & _
           spare & " column(s) the website sends have nowhere to go." & vbCrLf & vbCrLf & _
           "Both lists are on the Quote Headings sheet, side by side. Where one on " & _
           "the left is plainly the same thing as one on the right under another " & _
           "name, rename the Crown Quote List heading to match the website and they " & _
           "will join up." & vbCrLf & vbCrLf & _
           "Send me that sheet if you would rather I told you which to change.", _
           vbInformation, "Crown Superior"
End Sub


' ---------------------------------------------------------------------
' 2. A file, picked by hand, the old way
' ---------------------------------------------------------------------

Public Sub CrownImportQuoteFile()
    Dim picked As Variant
    Dim head As String, csv As String, path As String

    picked = Application.GetOpenFilename( _
        "Comma separated (*.csv), *.csv, All files (*.*), *.*", , _
        "Pick the Quotes file to bring in")

    If VarType(picked) = vbBoolean Then Exit Sub

    ' The website's own export can go straight through - it is already in
    ' the shape the tool reads.
    If CrownLooksLikeExport(CStr(picked)) Then
        ' A request already on Crown Quote List is REPLACED by the copy in the
        ' file (a corrected one from Customer Quotes > Download CSV), rather
        ' than skipped as "already on it".
        CrownDropListRowsInFile CStr(picked)
        CrownHandToTool CStr(picked)
        MsgBox "Brought in." & vbCrLf & CrownKeepThem() & vbCrLf & _
               "Edit Data is showing the row you had open.", _
               vbInformation, "Crown Superior"
        Exit Sub
    End If

    head = CrownQuoteHeader()

    If Len(head) = 0 Then
        MsgBox "That file is a Quotes sheet rather than a website export, so it " & _
               "has to be rearranged before the tool can read it - and the website " & _
               "has to say what the columns are." & vbCrLf & vbCrLf & _
               "The website did not answer just now. Try again in a moment.", _
               vbExclamation, "Crown Superior"
        Exit Sub
    End If

    csv = CrownQuoteSheetToExport(CStr(picked), head)

    If Len(csv) = 0 Then
        MsgBox "Nothing in that file looked like a quote." & vbCrLf & vbCrLf & _
               "It should be the Quotes tab saved as a csv - the one whose first " & _
               "column is " & QUOTE_SHEET_FIRST & ".", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    path = CrownWriteTemp(csv, "crown-quotefile-")
    CrownHandToTool path

    MsgBox "Brought in." & vbCrLf & CrownKeepThem() & vbCrLf & _
           "Edit Data is showing the row you had open.", vbInformation, "Crown Superior"
End Sub

' Is this already a website export? Column A of one says SubmissionId.
Private Function CrownLooksLikeExport(ByVal path As String) As Boolean
    Dim fileNumber As Integer
    Dim line As String
    Dim parts() As String

    On Error GoTo Finished

    fileNumber = FreeFile
    Open path For Input As #fileNumber
    If Not EOF(fileNumber) Then Line Input #fileNumber, line
    Close #fileNumber

    parts = CrownSplitCsvLine(line)

    If UBound(parts) >= 0 Then
        CrownLooksLikeExport = (StrComp(Trim$(parts(0)), "SubmissionId", vbTextCompare) = 0)
    End If

    Exit Function

Finished:
    On Error Resume Next
    Close #fileNumber
End Function

' The website's export header row, and nothing else.
Private Function CrownQuoteHeader() As String
    Dim csv As String
    Dim lines() As String

    csv = CrownPost(CrownBody("quotecsv") & "&limit=1")

    If Len(csv) = 0 Or Left$(csv, 5) = "error" Then Exit Function

    lines = Split(Replace(csv, vbCrLf, vbLf), vbLf)

    If UBound(lines) >= 0 Then CrownQuoteHeader = lines(0)
End Function

' ---------------------------------------------------------------------
' 3. Turning a Quotes sheet into a website export
' ---------------------------------------------------------------------
'
' The Quotes tab is the chatbot's own layout - saved_at, quote_type,
' first_name - and the tool reads the website's, which is wider and in a
' different order. This puts each heading under the column the website
' would have put it in.
'
' Matched by heading, never by position: a column added to the sheet
' should not move everything after it into the wrong box.

Private Function CrownQuotePairs() As Object
    Dim map As Object

    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = 1                     ' headings, so case does not matter

    map.Add "quote_type", "Coverage"
    map.Add "how_did_you_hear", "Source"
    map.Add "first_name", "First Name"
    map.Add "middle_name", "Middle name"
    map.Add "last_name", "Last Name"
    map.Add "phone", "Phone number "
    map.Add "email", "Email"
    map.Add "dob", "Date of Birth "
    map.Add "address", "Address"
    map.Add "city", "CIty"
    map.Add "state", "State"
    map.Add "zip", "Zip_Code"
    map.Add "drivers_license_number", "Drivers License Number"
    map.Add "license_state", "DL_state"
    map.Add "marital_status", "Marital Status "
    map.Add "gender", "Gender"
    map.Add "occupation", "JOB_TITLE_"
    map.Add "industry", "Industry_"
    map.Add "previous_company", "Name of previous insurance Carrier "
    map.Add "new_purchase", "New Purchase"
    map.Add "garaging_same_as_home", "garaging_address_the_same_as_home"
    map.Add "garaging_address", "Garagining_address"
    map.Add "garaging_city", "Garaging_city_"
    map.Add "garaging_state", "Garaging_state_"
    map.Add "garaging_zip", "Garaging_zip_"
    map.Add "second_driver", "Second driver"
    map.Add "driver_2_excluded", "Exclude "
    map.Add "driver_2_first_name", "Driver 2 First"
    map.Add "driver_2_last_name", "Driver 2 Last"
    map.Add "driver_2_dob", "Driver 2 dob"
    map.Add "driver_2_gender", "driver 2 Gender "
    map.Add "driver_2_marital_status", "Driver 2 Marital Status "
    map.Add "driver_2_relationship", "Driver_2_relation"
    map.Add "driver_2_license", "Driver 2 DL"
    map.Add "driver_2_license_state", "DL_state_Drv 2"
    map.Add "driver_2_industry", "Driver 2 industry "
    map.Add "driver_2_occupation", "Driver 2 JOB TITLE"
    map.Add "vehicle_1_year", "Year"
    map.Add "vehicle_1_make", "Make"
    map.Add "vehicle_1_model", "Model"
    map.Add "vehicle_1_vin", "Vin_Number"
    map.Add "vehicle_1_mileage", "Mileage "
    map.Add "vehicle_1_commercial", "vehicle 1 commercial use"
    map.Add "vehicle_1_deductibles", "Vehicle 1 Deductibles"
    map.Add "notes", "Notes"

    Set CrownQuotePairs = map
End Function

' Put a value into the words the website would have used.
'
' The website translates these on its way in - Georgia becomes GA, $250
' becomes 250/250 - so a file brought in by hand has to arrive saying the
' same things. Two ways in that disagree about what a state is called is
' worse than either way on its own.
Private Function CrownQuoteTidy(ByVal heading As String, ByVal value As String) As String
    Dim low As String
    Dim when As Date

    CrownQuoteTidy = value
    low = LCase$(Trim$(heading))

    If low = "state" Or low = "license_state" Or low = "garaging_state" _
       Or low = "driver_2_license_state" Then
        CrownQuoteTidy = CrownStateCode(value)
        Exit Function
    End If

    If low = "dob" Or low = "driver_2_dob" Then
        ' 9 Dec: read month/day/year by hand (CDate follows the PC's region) and
        ' written with a real "/" (a plain "/" in Format$ becomes the region's separator).
        If Not IsEmpty(CrownDobDate(value)) Then CrownQuoteTidy = Format$(CrownDobDate(value), "m\/d\/yyyy")
        Exit Function
    End If

    If low = "quote_type" Then
        If InStr(1, value, "full", vbTextCompare) > 0 Then
            CrownQuoteTidy = "Full Coverage Auto Insurance"
        ElseIf InStr(1, value, "liab", vbTextCompare) > 0 Then
            CrownQuoteTidy = "Liability Auto Insurance"
        End If
        Exit Function
    End If

    If low = "vehicle_1_deductibles" Then
        Dim digits As String
        digits = CrownDigits(value)

        If Len(digits) > 0 Then CrownQuoteTidy = digits & "/" & digits
        Exit Function
    End If

    If low = "new_purchase" Then
        If StrComp(Trim$(value), "yes", vbTextCompare) = 0 Then
            CrownQuoteTidy = "Yes (I am purchasing this vehicle now or in the near future)"
        Else
            CrownQuoteTidy = "No"
        End If
    End If
End Function

' Two letters for a state written out in full. Anything already two
' letters, or not a state at all, comes back as it was.
Private Function CrownStateCode(ByVal value As String) As String
    Dim names As Variant, codes As Variant
    Dim i As Long

    CrownStateCode = Trim$(value)
    If Len(CrownStateCode) <= 2 Then Exit Function

    names = Array("alabama", "alaska", "arizona", "arkansas", "california", "colorado", _
        "connecticut", "delaware", "district of columbia", "florida", "georgia", "hawaii", _
        "idaho", "illinois", "indiana", "iowa", "kansas", "kentucky", "louisiana", "maine", _
        "maryland", "massachusetts", "michigan", "minnesota", "mississippi", "missouri", _
        "montana", "nebraska", "nevada", "new hampshire", "new jersey", "new mexico", _
        "new york", "north carolina", "north dakota", "ohio", "oklahoma", "oregon", _
        "pennsylvania", "rhode island", "south carolina", "south dakota", "tennessee", _
        "texas", "utah", "vermont", "virginia", "washington", "west virginia", "wisconsin", _
        "wyoming")

    codes = Array("AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "DC", "FL", "GA", "HI", _
        "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", _
        "MT", "NE", "NV", "NH", "NJ", "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", _
        "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY")

    For i = LBound(names) To UBound(names)
        If StrComp(CrownStateCode, CStr(names(i)), vbTextCompare) = 0 Then
            CrownStateCode = CStr(codes(i))
            Exit Function
        End If
    Next i
End Function

Private Function CrownQuoteSheetToExport(ByVal path As String, ByVal head As String) As String
    Dim pairs As Object, where As Object
    Dim columns() As String, sheetHead() As String, parts() As String
    Dim fileNumber As Integer
    Dim line As String, out As String, cell As String
    Dim i As Long, at As Long, rows As Long
    Dim line2() As String

    Set pairs = CrownQuotePairs()
    columns = CrownSplitCsvLine(head)

    ' Which column of the export each form field sits in.
    Set where = CreateObject("Scripting.Dictionary")
    where.CompareMode = 1

    For i = LBound(columns) To UBound(columns)
        If Not where.Exists(Trim$(columns(i))) Then where.Add Trim$(columns(i)), i
    Next i

    On Error GoTo Finished

    fileNumber = FreeFile
    Open path For Input As #fileNumber

    If EOF(fileNumber) Then GoTo Finished

    Line Input #fileNumber, line
    sheetHead = CrownSplitCsvLine(line)
    out = head

    Do Until EOF(fileNumber)
        Line Input #fileNumber, line

        If Len(Trim$(line)) > 0 Then
            parts = CrownSplitCsvLine(line)

            ReDim line2(LBound(columns) To UBound(columns))

            For i = LBound(sheetHead) To UBound(sheetHead)
                If i <= UBound(parts) Then
                    cell = Trim$(parts(i))

                    ' "none" is how that sheet writes an empty box.
                    If StrComp(cell, "none", vbTextCompare) = 0 Then cell = ""

                    If Len(cell) > 0 And pairs.Exists(Trim$(sheetHead(i))) Then
                        If where.Exists(pairs(Trim$(sheetHead(i)))) Then
                            at = where(pairs(Trim$(sheetHead(i))))
                            line2(at) = CrownQuoteTidy(sheetHead(i), cell)
                        End If
                    End If
                End If
            Next i

            out = out & vbLf & CrownJoinCsv(line2)
            rows = rows + 1
        End If
    Loop

Finished:
    On Error Resume Next
    Close #fileNumber
    On Error GoTo 0

    If rows > 0 Then CrownQuoteSheetToExport = out
End Function

' One row back into csv, quoting anything that needs it.
Private Function CrownJoinCsv(ByRef cells() As String) As String
    Dim i As Long, out As String, cell As String

    For i = LBound(cells) To UBound(cells)
        cell = cells(i)

        If InStr(cell, """") > 0 Or InStr(cell, ",") > 0 _
           Or InStr(cell, vbLf) > 0 Or InStr(cell, vbCr) > 0 Then
            cell = """" & Replace(cell, """", """""") & """"
        End If

        If i > LBound(cells) Then out = out & ","
        out = out & cell
    Next i

    CrownJoinCsv = out
End Function


' ---------------------------------------------------------------------
' 3. Keeping them on Crown Quote List
' ---------------------------------------------------------------------
'
' Output is whatever was brought in just now - it gets cleared and rebuilt
' every time. Crown Quote List is the one that keeps them.
'
' Nothing is mapped here. Both sheets are built from the same list of
' headings by your own code, so a row can be copied straight across. That
' is checked before anything moves: if the two heading rows ever stop
' agreeing, this stops and says so rather than putting a date of birth
' under Gender.
'
' The website's quote number arrives in the "Submitter's User ID" column -
' that is where your m54 puts it - so a quote already on the list is
' recognised and left alone.
Private Function CrownAppendToQuoteList(ByRef added As Long, ByRef already As Long, _
                                        ByRef why As String) As Boolean
    Dim source As Worksheet, target As Worksheet
    Dim seen As Object, fromColumn As Object
    Dim lastSourceRow As Long, lastTargetRow As Long
    Dim sourceCols As Long, targetCols As Long
    Dim idSource As Long, idTarget As Long
    Dim r As Long, c As Long, blanks As Long
    Dim heading As String, id As String
    Dim orphans As String

    added = 0
    already = 0
    why = ""

    On Error Resume Next
    Set source = ThisWorkbook.Sheets("Output")
    Set target = ThisWorkbook.Sheets("Crown Quote List")
    On Error GoTo 0

    If source Is Nothing Then
        why = "there is no Output sheet"
        Exit Function
    End If

    If target Is Nothing Then
        why = "there is no Crown Quote List sheet"
        Exit Function
    End If

    sourceCols = source.Cells(1, source.Columns.Count).End(xlToLeft).Column

    If sourceCols < 2 Then
        why = "Output has no headings on it"
        Exit Function
    End If

    lastSourceRow = CrownLastUsedRow(source, sourceCols)

    If lastSourceRow < 2 Then
        CrownAppendToQuoteList = True              ' nothing came in; nothing to do
        Exit Function
    End If

    ' An empty list gets Output's headings, so the first run sets it up.
    If Len(Trim$(CStr(target.Cells(1, 1).value))) = 0 Then
        For c = 1 To sourceCols
            target.Cells(1, c).value = source.Cells(1, c).value
        Next c
    End If

    targetCols = target.Cells(1, target.Columns.Count).End(xlToLeft).Column

    If targetCols < 2 Then
        why = "Crown Quote List has no headings on it"
        Exit Function
    End If

    ' Which column on Output each heading lives in. Matched by NAME, so a
    ' heading renamed or moved on either sheet costs that one column at
    ' worst instead of stopping the whole import.
    Set fromColumn = CreateObject("Scripting.Dictionary")
    fromColumn.CompareMode = 1

    For c = 1 To sourceCols
        heading = CrownFlatHeading(CStr(source.Cells(1, c).value))
        If Len(heading) > 0 And Not fromColumn.Exists(heading) Then fromColumn.Add heading, c
    Next c

    ' Anything Output has that the list has no home for. Reported rather
    ' than dropped silently - a column quietly going missing is how you
    ' find out six months later that nobody has the mileage.
    For c = 1 To sourceCols
        heading = Trim$(CStr(source.Cells(1, c).value))

        If Len(heading) > 0 Then
            If CrownColumnNamed(target, targetCols, heading) = 0 Then
                If Len(orphans) > 0 Then orphans = orphans & ", "
                orphans = orphans & heading & CrownWhere(source, c)
            End If
        End If
    Next c

    idTarget = CrownColumnNamed(target, targetCols, QUOTE_ID_HEADING)
    idSource = 0
    If fromColumn.Exists(CrownFlatHeading(QUOTE_ID_HEADING)) Then
        idSource = fromColumn(CrownFlatHeading(QUOTE_ID_HEADING))
    End If

    If idTarget = 0 Or idSource = 0 Then
        why = "there is no """ & QUOTE_ID_HEADING & """ column on " & _
              IIf(idTarget = 0, "Crown Quote List", "Output") & _
              ", so a quote already on the list could not be recognised." & vbCrLf & _
              "Nothing has been copied."
        Exit Function
    End If

    lastTargetRow = CrownLastUsedRow(target, targetCols)

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1

    For r = 2 To lastTargetRow
        id = Trim$(CStr(target.Cells(r, idTarget).value))
        If Len(id) > 0 And Not seen.Exists(id) Then seen.Add id, True
    Next r

    For r = 2 To lastSourceRow
        id = Trim$(CStr(source.Cells(r, idSource).value))

        If Len(id) > 0 And seen.Exists(id) Then
            already = already + 1
        Else
            lastTargetRow = lastTargetRow + 1

            For c = 1 To targetCols
                heading = CrownFlatHeading(CStr(target.Cells(1, c).value))

                If Len(heading) > 0 Then
                    If fromColumn.Exists(heading) Then
                        target.Cells(lastTargetRow, c).value = _
                            source.Cells(r, fromColumn(heading)).value
                    End If
                End If
            Next c

            If Len(id) > 0 Then seen.Add id, True
            added = added + 1
        End If
    Next r

    ' Columns the list wants that Output never sends. NAMED, not just
    ' counted: the two lists have to be read side by side to see which
    ' heading on one is the same thing as which heading on the other, and
    ' a number on its own cannot be paired with anything.
    Dim unfilled As String

    For c = 1 To targetCols
        heading = Trim$(CStr(target.Cells(1, c).value))

        If Len(heading) > 0 Then
            ' Matched on the flattened name, but REPORTED with the sheet's
            ' own spelling - he has to find the column by eye afterwards.
            If Not fromColumn.Exists(CrownFlatHeading(heading)) Then
                blanks = blanks + 1
                If Len(unfilled) > 0 Then unfilled = unfilled & ", "
                unfilled = unfilled & heading & CrownWhere(target, c)
            End If
        End If
    Next c

    If blanks > 0 Then
        why = blanks & " column(s) on Crown Quote List get nothing from the website: " & unfilled
    End If

    If Len(orphans) > 0 Then
        If Len(why) > 0 Then why = why & vbCrLf
        why = why & "the website sends these (columns on Output) and the list has nowhere " & _
              "to put them: " & orphans
    End If

    If Len(why) > 0 Then
        why = why & vbCrLf & "Rename one side to match the other and they will line up."
    End If

    CrownAppendToQuoteList = True
End Function

' The last row with anything on it, looked for across the whole width.
' Column A alone is not safe - a quote with no source on it leaves A empty.
Private Function CrownLastUsedRow(ByVal ws As Worksheet, ByVal columns As Long) As Long
    Dim found As Range

    On Error Resume Next
    Set found = ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, columns)) _
        .Find(What:="*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0

    If Not found Is Nothing Then CrownLastUsedRow = found.Row
End Function

' No longer used - kept because it is the clearest statement of why the
' copy must never be positional, and it is worth being able to run it by
' hand if two sheets ever need comparing.
Private Function CrownSameHeadings(ByVal source As Worksheet, ByVal target As Worksheet, _
                                   ByVal columns As Long, ByRef why As String) As Boolean
    Dim c As Long
    Dim a As String, b As String

    For c = 1 To columns
        a = Trim$(CStr(source.Cells(1, c).value))
        b = Trim$(CStr(target.Cells(1, c).value))

        If StrComp(a, b, vbTextCompare) <> 0 Then
            why = "the headings on Output and Crown Quote List stopped agreeing at column " & c & _
                  " - Output says """ & a & """ and the list says """ & b & """." & vbCrLf & _
                  "Nothing has been copied. Rebuild the list with your usual import and try again."
            Exit Function
        End If
    Next c

    CrownSameHeadings = True
End Function

' A column as the sheet shows it: "BK" for 63.
'
' Taken from Excel's own address for the cell rather than worked out by
' hand, so it cannot disagree with the letters along the top of the sheet.
Private Function CrownColumnLetter(ByVal ws As Worksheet, ByVal c As Long) As String
    CrownColumnLetter = Split(ws.Cells(1, c).Address(True, False), "$")(0)
End Function

' "(column BK, 63)" - letter for finding it, number for counting.
Private Function CrownWhere(ByVal ws As Worksheet, ByVal c As Long) As String
    CrownWhere = " (column " & CrownColumnLetter(ws, c) & ", " & c & ")"
End Function

' A heading reduced to its words, for matching only.
'
' Runs of whitespace become one space and non-breaking spaces become
' ordinary ones first - those survive Trim and cannot be seen, so a
' heading carrying one looks identical to the eye and matches nothing.
'
' The heading itself is never changed by this; both sheets keep whatever
' they have. This is only what the two are compared ON.
Private Function CrownFlatHeading(ByVal heading As String) As String
    Dim out As String

    out = Replace(heading, Chr$(160), " ")
    out = Replace(out, vbTab, " ")
    out = Replace(out, vbCr, " ")
    out = Replace(out, vbLf, " ")

    Do While InStr(1, out, "  ") > 0
        out = Replace(out, "  ", " ")
    Loop

    CrownFlatHeading = Trim$(out)
End Function


Private Function CrownColumnNamed(ByVal ws As Worksheet, ByVal columns As Long, _
                                  ByVal heading As String) As Long
    Dim c As Long
    Dim want As String

    want = CrownFlatHeading(heading)

    For c = 1 To columns
        If StrComp(CrownFlatHeading(CStr(ws.Cells(1, c).value)), want, vbTextCompare) = 0 Then
            CrownColumnNamed = c
            Exit Function
        End If
    Next c
End Function

' Everything after the tool has filled Output: put the new ones on the
' list, and say what happened.
Private Function CrownKeepThem() As String
    Dim added As Long, already As Long
    Dim why As String

    If Not CrownAppendToQuoteList(added, already, why) Then
        CrownKeepThem = "NOT added to Crown Quote List - " & why
        Exit Function
    End If

    CrownKeepThem = added & " added to Crown Quote List"

    If already > 0 Then
        CrownKeepThem = CrownKeepThem & ", " & already & " were already on it"
    End If

    CrownKeepThem = CrownKeepThem & "."

    ' why is not only for failures any more - it carries what did not line
    ' up on a copy that otherwise worked.
    If Len(why) > 0 Then
        CrownKeepThem = CrownKeepThem & vbCrLf & "Worth knowing: " & why & "."
    End If
End Function

' ---------------------------------------------------------------------
' 5. Sending the finished quote back
' ---------------------------------------------------------------------
'
' Quote somebody the way you always have, then run this. It finds who is
' on Edit Data, asks for the figures, and sends them to the website. The
' website shows them on that customer's own page and writes them to the
' Google sheet for the phone system.
'
' Nothing has to be retyped onto the website and nothing has to be found
' on it - the request number travels with the quote.

Public Sub CrownSendQuote()
    Dim output As Worksheet
    Dim columns As Long, idColumn As Long
    Dim submissionId As Long
    Dim who As String, answer As String
    Dim carrier As String, premium As String, down As String
    Dim monthly As String, term As String, note As String
    Dim names As Variant, values As Variant

    On Error Resume Next
    Set output = ThisWorkbook.Sheets("Output")
    On Error GoTo 0

    If output Is Nothing Then
        MsgBox "This needs the Output sheet.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    columns = output.Cells(1, output.Columns.Count).End(xlToLeft).Column

    If columns < 2 Then
        MsgBox "There is no quote on Output." & vbCrLf & vbCrLf & _
               "Put one there first: stand on the customer's row on Crown Quote List " & _
               "and run CrownQuoteToEditData.", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    ' Row 2 of Output is the one quote CrownQuoteToEditData put there, and
    ' it is the one Edit Data is showing. Taking the number from anywhere
    ' else would risk sending this quote to a different customer.
    idColumn = CrownColumnNamed(output, columns, QUOTE_ID_HEADING)

    If idColumn > 0 Then submissionId = Val(output.Cells(2, idColumn).value)

    who = CrownWhoIsOnRow(output, columns, 2)

    If submissionId < 1 Then
        answer = InputBox( _
            "I cannot see a website request number on this quote." & vbCrLf & vbCrLf & _
            "It is on the customer's card on the website - Get a quote, " & _
            "Customer Quotes - and reads ""Request 12227"" or similar." & vbCrLf & vbCrLf & _
            "Type the number:", "Crown Superior")

        If Len(Trim$(answer)) = 0 Then Exit Sub

        submissionId = Val(answer)

        If submissionId < 1 Then
            MsgBox "That is not a request number.", vbExclamation, "Crown Superior"
            Exit Sub
        End If
    End If

    carrier = Trim$(InputBox("Which company is this quote with?" & vbCrLf & vbCrLf & _
                             "For: " & who, "Crown Superior - 1 of 5"))
    If Len(carrier) = 0 Then Exit Sub

    premium = CrownAskMoney("Total premium", who, carrier)
    If premium = CANCELLED Then Exit Sub

    down = CrownAskMoney("Down payment - the carrier's own figure, " & _
                         "without your autoclub amount", who, carrier)
    If down = CANCELLED Then Exit Sub

    monthly = CrownAskMoney("Monthly payment", who, carrier)
    If monthly = CANCELLED Then Exit Sub

    term = Trim$(InputBox("How long is the term?" & vbCrLf & vbCrLf & _
                          "For: " & who & " - " & carrier, "Crown Superior - 5 of 5", "6 months"))

    note = Trim$(InputBox("Anything the customer should know?" & vbCrLf & vbCrLf & _
                          "This is shown to them on their own page. Leave it blank if " & _
                          "there is nothing to say.", "Crown Superior"))

    ' Shown before it goes. These figures land on the customer's own page
    ' and in the phone system, so the last chance to catch a slip is here
    ' and not after they have read it.
    If MsgBox("Send this to the website?" & vbCrLf & vbCrLf & _
              "   Customer   " & who & vbCrLf & _
              "   Request    " & submissionId & vbCrLf & _
              "   Company    " & carrier & vbCrLf & _
              "   Total      " & CrownOrNothing(premium) & vbCrLf & _
              "   Down       " & CrownOrNothing(down) & vbCrLf & _
              "   Monthly    " & CrownOrNothing(monthly) & vbCrLf & _
              "   Term       " & CrownOrNothing(term) & vbCrLf & _
              "   Note       " & CrownOrNothing(note) & vbCrLf & vbCrLf & _
              "Your autoclub amount is added by the website, so the customer " & _
              "will see more than the down payment above.", _
              vbYesNo + vbQuestion, "Crown Superior") <> vbYes Then
        Exit Sub
    End If

    names = Array("carrier", "state", "premium", "down", "monthly", "term", "note", "who")
    values = Array(carrier, "quoted", premium, down, monthly, term, note, "the quoting tool")

    answer = CrownQuoteResult(submissionId, names, values)

    If Len(Trim$(answer)) = 0 Then
        MsgBox "The website did not answer, so nothing was sent." & vbCrLf & vbCrLf & _
               "Try again in a moment. Nothing has been half done - either it " & _
               "arrives or it does not.", vbExclamation, "Crown Superior"

        Exit Sub
    End If

    If InStr(1, answer, """ok"":true", vbTextCompare) = 0 Then
        MsgBox "The website refused it:" & vbCrLf & vbCrLf & answer, _
               vbExclamation, "Crown Superior"

        Exit Sub
    End If

    ' Every quote that goes out is written on Output History (24 Oct).
    CrownLogQuoteHistory carrier, down, monthly, term

    MsgBox "Sent." & vbCrLf & vbCrLf & _
           who & " can see this on their own quote page now." & _
           IIf(InStr(1, answer, "written to the sheet", vbTextCompare) > 0, _
               vbCrLf & "It is on the Google sheet as well.", _
               vbCrLf & "The Google sheet is not connected, so it is on the website only.") & _
           vbCrLf & vbCrLf & _
           "Quoting the same company again replaces these figures rather " & _
           "than adding a second quote.", vbInformation, "Crown Superior"
End Sub

Private Function CrownAskMoney(ByVal what As String, ByVal who As String, _
                               ByVal carrier As String) As String
    Dim answer As String

    Do
        answer = InputBox(what & "?" & vbCrLf & vbCrLf & _
                          "For: " & who & " - " & carrier & vbCrLf & vbCrLf & _
                          "Figures only - 1143.16, not $1,143.16. Leave it blank if " & _
                          "this one does not apply.", "Crown Superior")

        If StrPtr(answer) = 0 Then
            CrownAskMoney = CANCELLED          ' Cancel, not an empty box

            Exit Function
        End If

        answer = Trim$(answer)

        If Len(answer) = 0 Then
            CrownAskMoney = ""

            Exit Function
        End If

        ' Cleaned rather than refused - somebody typing $1,143.16 means
        ' 1143.16 and being told off for it helps nobody.
        answer = Replace(Replace(Replace(answer, "$", ""), ",", ""), " ", "")

        If IsNumeric(answer) Then
            CrownAskMoney = answer

            Exit Function
        End If

        MsgBox answer & " is not an amount. Try again.", vbExclamation, "Crown Superior"
    Loop
End Function

Private Function CrownOrNothing(ByVal text As String) As String
    CrownOrNothing = IIf(Len(Trim$(text)) = 0, "(not given)", text)
End Function


' ---------------------------------------------------------------------
' 4. One quote onto Edit Data
' ---------------------------------------------------------------------
'
' Stand on the row you want on Crown Quote List and run this. That
' customer goes onto Edit Data and you can quote them.
'
' RetrieveDataByRowNumber reads a row number out of Edit Data C5 and takes
' that row off Output, so this puts the heading row and the one quote on
' Output and points C5 at row 2. That is the same state you were getting
' to by clearing Output down to a single row by hand.

Public Sub CrownQuoteToEditData()
    Dim list As Worksheet, output As Worksheet, edit As Worksheet
    Dim columns As Long, lastRow As Long, wanted As Long
    Dim answer As String
    Dim who As String

    On Error Resume Next
    Set list = ThisWorkbook.Sheets("Crown Quote List")
    Set output = ThisWorkbook.Sheets("Output")
    Set edit = ThisWorkbook.Sheets("Edit Data")
    On Error GoTo 0

    If list Is Nothing Or output Is Nothing Or edit Is Nothing Then
        MsgBox "This needs the Crown Quote List, Output and Edit Data sheets.", _
               vbExclamation, "Crown Superior"
        Exit Sub
    End If

    columns = list.Cells(1, list.Columns.Count).End(xlToLeft).Column
    lastRow = CrownLastUsedRow(list, columns)

    If columns < 2 Or lastRow < 2 Then
        MsgBox "There are no quotes on Crown Quote List yet." & vbCrLf & vbCrLf & _
               "Run CrownFetchNewQuotes or CrownImportQuoteFile first.", _
               vbExclamation, "Crown Superior"
        Exit Sub
    End If

    ' The row the cursor is on, when the cursor is on that sheet. Otherwise
    ' ask, because guessing which customer he meant is not a thing to do.
    wanted = 0

    ' Guarded: Selection is not always a range - click a picture or a chart
    ' and asking it for a row stops the macro with an error instead of
    ' asking which customer was meant.
    If ActiveSheet Is list Then
        On Error Resume Next

        If TypeName(Selection) = "Range" Then
            If Selection.Row >= 2 And Selection.Row <= lastRow Then wanted = Selection.Row
        End If

        On Error GoTo 0
    End If

    If wanted = 0 Then
        answer = InputBox("Which row of Crown Quote List?" & vbCrLf & vbCrLf & _
                          "Quotes are on rows 2 to " & lastRow & "." & vbCrLf & _
                          "(Or close this, click the row you want on that sheet, and run it again.)", _
                          "Crown Superior")

        If Len(Trim$(answer)) = 0 Then Exit Sub
        If Not IsNumeric(answer) Then
            MsgBox "That is not a row number.", vbExclamation, "Crown Superior"
            Exit Sub
        End If

        wanted = CLng(answer)
    End If

    If wanted < 2 Or wanted > lastRow Then
        MsgBox "Row " & wanted & " is not one of the quotes. They are on rows 2 to " & _
               lastRow & ".", vbExclamation, "Crown Superior"
        Exit Sub
    End If

    who = CrownWhoIsOnRow(list, columns, wanted)

    CrownPlaceRow list, output, edit, columns, wanted

    On Error Resume Next
    edit.Activate
    On Error GoTo 0

    MsgBox "On Edit Data now:" & vbCrLf & vbCrLf & "   " & who & vbCrLf & vbCrLf & _
           "Output is holding that one quote. Crown Quote List still has all of them.", _
           vbInformation, "Crown Superior"
End Sub

' Whose quote is on this row, for the message - so he can see at a glance
' that the right customer landed.
' Put one row of Crown Quote List onto Output and bring it up on Edit
' Data. The placing itself, with nothing about how the row was chosen -
' so choosing it by hand and choosing it by request number end at exactly
' the same state.
Private Sub CrownPlaceRow(ByVal list As Worksheet, ByVal output As Worksheet, _
                          ByVal edit As Worksheet, ByVal columns As Long, _
                          ByVal wanted As Long)
    Application.ScreenUpdating = False

    output.Cells.Clear
    list.Range(list.Cells(1, 1), list.Cells(1, columns)).Copy output.Cells(1, 1)
    list.Range(list.Cells(wanted, 1), list.Cells(wanted, columns)).Copy
    output.Cells(2, 1).PasteSpecial xlPasteValues
    Application.CutCopyMode = False

    CrownFixLicenses output, columns

    edit.Range("C5").value = 2

    Application.ScreenUpdating = True

    RetrieveDataByRowNumber
End Sub


' Georgia license numbers are 9 digits, and many start with 0 - which
' Excel drops the moment the number lands in a cell, so United and Verve
' got 8 digits ("License number should be 9 numeric digits"). On the
' quote now on Output (row 2), a Georgia (or no-state) license of exactly
' 8 digits gets its 0 back, stored as text so it stays. Anything else is
' left as it is (Tony, 25 Oct).
Private Sub CrownFixLicenses(ByVal output As Worksheet, ByVal columns As Long)
    Dim n As Long, colL As Long, colS As Long
    Dim have As String, state As String

    For n = 1 To 4
        colL = CrownColumnNamed(output, columns, IIf(n = 1, "Drivers License Number", "Driver " & n & " Driver's License Number"))
        colS = CrownColumnNamed(output, columns, "License State " & n)

        If colL > 0 Then
            have = Trim$(CStr(output.Cells(2, colL).value))
            state = ""
            If colS > 0 Then state = UCase$(Trim$(CStr(output.Cells(2, colS).value)))

            If (state = "" Or state = "GA") And Len(have) = 8 And have Like "########" Then
                output.Cells(2, colL).NumberFormat = "@"
                output.Cells(2, colL).value = "0" & have
                CrownNoteBlocker "license for driver " & n & ": the leading 0 Excel dropped was put back"
            End If
        End If
    Next n
End Sub


' Take off Crown Quote List every request whose number starts a line of
' this website export (first column "SubmissionId").
Private Sub CrownDropListRowsInFile(ByVal path As String)
    Dim fileNumber As Integer, line As String, num As String
    Dim ids As Object, list As Worksheet
    Dim columns As Long, lastRow As Long, idColumn As Long, r As Long

    Set ids = CreateObject("Scripting.Dictionary")

    On Error GoTo Done
    fileNumber = FreeFile
    Open path For Input As #fileNumber
    Do While Not EOF(fileNumber)
        Line Input #fileNumber, line
        num = Replace(Split(line & ",", ",")(0), """", "")
        If Len(num) >= 4 And IsNumeric(num) And InStr(num, ".") = 0 Then ids(CLng(num)) = True
    Loop
    Close #fileNumber

    If ids.Count = 0 Then Exit Sub

    Set list = ThisWorkbook.Sheets("Crown Quote List")
    columns = list.Cells(1, list.Columns.Count).End(xlToLeft).Column
    lastRow = CrownLastUsedRow(list, columns)
    idColumn = CrownColumnNamed(list, columns, QUOTE_ID_HEADING)

    If idColumn < 1 Then Exit Sub

    For r = lastRow To 2 Step -1
        If ids.Exists(CLng(Val(list.Cells(r, idColumn).value))) Then list.Rows(r).Delete
    Next r
    Exit Sub

Done:
    On Error Resume Next
    Close #fileNumber
End Sub


' Read one request again from the website and put the fresh copy on
' Crown Quote List in place of the old one - so a request corrected on the
' website (Edit request on Customer Quotes) is quoted with the corrected
' details, not the ones brought in the first time (Tony, 24 Oct).
'
' The old row is only taken off once a good copy has come back; if the
' website does not answer, the row that was there is used as before.
'
' @return "" when nothing changed, otherwise what happened
Public Function CrownRefreshQuoteById(ByVal submissionId As Long) As String
    Dim csv As String, path As String
    Dim lines() As String
    Dim list As Worksheet
    Dim columns As Long, lastRow As Long, idColumn As Long, r As Long

    If submissionId < 1 Then Exit Function

    csv = CrownPost(CrownBody("quotecsv") & "&id=" & submissionId)

    If Len(csv) = 0 Or Left$(csv, 5) = "error" Then Exit Function

    lines = Split(Replace(csv, vbCrLf, vbLf), vbLf)

    If UBound(lines) < 1 Then Exit Function
    If InStr(1, lines(0), "SubmissionId", vbTextCompare) = 0 Then Exit Function
    If InStr(1, csv, CStr(submissionId), vbBinaryCompare) = 0 Then Exit Function

    On Error Resume Next
    Set list = ThisWorkbook.Sheets("Crown Quote List")
    On Error GoTo 0

    If Not list Is Nothing Then
        columns = list.Cells(1, list.Columns.Count).End(xlToLeft).Column
        lastRow = CrownLastUsedRow(list, columns)
        idColumn = CrownColumnNamed(list, columns, QUOTE_ID_HEADING)

        If idColumn > 0 Then
            For r = lastRow To 2 Step -1
                If Val(list.Cells(r, idColumn).value) = submissionId Then list.Rows(r).Delete
            Next r
        End If
    End If

    path = CrownWriteTemp(csv, "crown-quote-" & submissionId & "-")
    CrownHandToTool path

    CrownRefreshQuoteById = "read again from the website: " & CrownKeepThem()
End Function


' The same, chosen by the website's request number rather than by where
' the cursor happens to be - which is how the runner picks them, there
' being no cursor at four in the morning.
Public Function CrownLoadQuoteById(ByVal submissionId As Long, ByRef who As String) As Boolean
    Dim list As Worksheet, output As Worksheet, edit As Worksheet
    Dim columns As Long, lastRow As Long, idColumn As Long, r As Long

    On Error Resume Next
    Set list = ThisWorkbook.Sheets("Crown Quote List")
    Set output = ThisWorkbook.Sheets("Output")
    Set edit = ThisWorkbook.Sheets("Edit Data")
    On Error GoTo 0

    If list Is Nothing Or output Is Nothing Or edit Is Nothing Then Exit Function

    columns = list.Cells(1, list.Columns.Count).End(xlToLeft).Column
    lastRow = CrownLastUsedRow(list, columns)
    idColumn = CrownColumnNamed(list, columns, QUOTE_ID_HEADING)

    If columns < 2 Or lastRow < 2 Or idColumn < 1 Then Exit Function

    For r = 2 To lastRow
        If Val(list.Cells(r, idColumn).value) = submissionId Then
            who = CrownWhoIsOnRow(list, columns, r)
            CrownPlaceRow list, output, edit, columns, r
            CrownLoadQuoteById = True

            Exit Function
        End If
    Next r
End Function


' 20 Nov (Tony, Corrine Mack: "it still coming back and quoting without 3rd
' driver"). The quoting macros read every driver from FIXED columns on Output
' (driver 3's first name is column 56), but the request reaches Output through
' Crown Quote List, matched by heading name - a heading the list does not
' have, or has under another name, never arrives. So after loading, drivers 2
' to 4 are checked against the request on the website, field by field, and
' any column that is blank or different is written straight into its fixed
' column on Output (and Edit Data is re-read). What was changed goes in
' QuoteLook. Returns how many cells were put right.
Public Function CrownSyncDriversFromSite(ByVal submissionId As Long) As Long
    Dim csv As String, nl As Long, head() As String, vals() As String
    Dim site As Object, output As Worksheet, map As Variant, m As Variant
    Dim k As Long, want As String, have As String, fixed As String, n As Long

    On Error GoTo Done

    csv = CrownPost(CrownBody("quotecsv") & "&id=" & submissionId)
    If Len(csv) = 0 Or Left$(csv, 5) = "error" Then Exit Function

    nl = InStr(csv, vbLf)
    If nl = 0 Then Exit Function
    head = CrownSplitCsvLine(Replace(Left$(csv, nl - 1), vbCr, ""))
    vals = CrownSplitCsvLine(Mid$(csv, nl + 1))

    Set site = CreateObject("Scripting.Dictionary")
    site.CompareMode = 1
    For k = 0 To UBound(head)
        If k <= UBound(vals) Then
            If Not site.Exists(Trim$(head(k))) Then site.Add Trim$(head(k)), Trim$(Replace(Replace(vals(k), vbCr, ""), vbLf, " "))
        End If
    Next k
    If Not site.Exists("SubmissionId") Then Exit Function
    If Val(site("SubmissionId")) <> submissionId Then Exit Function

    Set output = ThisWorkbook.Sheets("Output")

    ' website field (name trimmed) -> Output column (modZVariable)
    ' 9 Dec: driver 1's date of birth, gender and marital status too (United read
    ' "Married " as Single; a day/month PC lost or flipped the date of birth).
    map = Array( _
        Array("Date of Birth", colDriverDOB1), Array("Gender", colDriverGender1), Array("Marital Status", colDriverMaritalStatus1), _
        Array("Second driver", colDriver2), Array("Driver_2_relation", colDriverRelation2), Array("Exclude", colDriverExcluded2), _
        Array("Driver 2 First", colDriverFirstName2), Array("Driver 2 Last", colDriverLastName2), Array("Driver 2 dob", colDriverDOB2), _
        Array("driver 2 Gender", colDriverGender2), Array("Driver 2 Marital Status", colDriverMaritalStatus2), Array("Driver 2 DL", colDriverLicense2), _
        Array("DL_state_Drv 2", colLicenseState2), _
        Array("third_driver_", colDriver3), Array("Exclude  driver 3", colDriverExcluded3), Array("Driver_3_relation", colDriverRelation3), _
        Array("Driver 3 First", colDriverFirstName3), Array("Driver 3 Last", colDriverLastName3), Array("Driver 3 dob", colDriverDOB3), _
        Array("driver 3 Gender", colDriverGender3), Array("Driver 3 Marital Status", colDriverMaritalStatus3), Array("Driver 3 DL", colDriverLicense3), _
        Array("DL_state_Drv 3_copy", colLicenseState3), Array("Driver 3 industry", colDriverIndustry3), Array("Driver  3 JOB TITLE", colDriverJobTitle3), _
        Array("Fouth driver", colDriver4), Array("Exclude  driver 4", colDriverExcluded4), Array("Driver_4_relation_copy", colDriverRelation4), _
        Array("Driver 4 First", colDriverFirstName4), Array("Driver 4 Last", colDriverLastName4), Array("Driver 4 dob", colDriverDOB4), _
        Array("driver 4 Gender", colDriverGender4), Array("Driver 4 Marital Status", colDriverMaritalStatus4), Array("Driver 4 DL", colDriverLicense4), _
        Array("DL_state_Drv 4_copy_copy", colLicenseState4))

    For Each m In map
        If site.Exists(CStr(m(0))) Then
            want = CStr(site(CStr(m(0))))
            If LCase$(want) = "select" Then want = ""
            have = Trim$(CStr(output.Cells(2, CLng(m(1))).Text))

            If InStr(1, CStr(m(0)), "dob", vbTextCompare) > 0 Or StrComp(CStr(m(0)), "Date of Birth", vbTextCompare) = 0 Then
                ' "2 / 21 / 1999" on the website, a real date on Output. 9 Dec: read
                ' month/day/year by hand, and a date stored as text is rewritten as a date.
                Dim wantD As Variant, haveD As Variant
                wantD = CrownDobDate(want)
                haveD = output.Cells(2, CLng(m(1))).value
                If Not IsEmpty(wantD) Then
                    If VarType(haveD) = vbDate Then
                        If CLng(haveD) = CLng(wantD) Then GoTo NextField
                    End If
                    output.Cells(2, CLng(m(1))).NumberFormat = "mm/dd/yyyy"
                    output.Cells(2, CLng(m(1))).value = wantD
                    fixed = fixed & ", " & CStr(m(0)) & " '" & have & "' -> '" & want & "'"
                    n = n + 1
                    GoTo NextField
                End If
            End If

            ' Only blanks are filled for a licence (the leading-zero fix on
            ' Output must not be undone); every other field takes the website's.
            If InStr(1, CStr(m(0)), " DL", vbTextCompare) > 0 And Left$(CStr(m(0)), 2) <> "DL" Then
                If Len(have) > 0 Or Len(want) = 0 Then GoTo NextField
            End If

            ' 9 Dec: compared with what is really in the cell, so "Married " is put right too.
            If StrComp(CStr(output.Cells(2, CLng(m(1))).value), want, vbTextCompare) <> 0 Then
                output.Cells(2, CLng(m(1))).NumberFormat = "@"
                output.Cells(2, CLng(m(1))).value = want
                fixed = fixed & ", " & CStr(m(0)) & " '" & have & "' -> '" & want & "'"
                n = n + 1
            End If
        End If
NextField:
    Next m

    If n > 0 Then
        CrownNoteBlocker "Request " & submissionId & ": " & n & " driver box(es) on Output did not match the website and were put right" & fixed
        On Error Resume Next
        ThisWorkbook.Sheets("Edit Data").Range("C5").value = 2
        RetrieveDataByRowNumber
    Else
        CrownNoteBlocker "Request " & submissionId & ": drivers 2-4 on Output match the website (driver 3: '" & _
                         Trim$(CStr(output.Cells(2, colDriverFirstName3).Text)) & "')"
    End If

    CrownSyncDriversFromSite = n
Done:
End Function


Private Function CrownWhoIsOnRow(ByVal ws As Worksheet, ByVal columns As Long, _
                                 ByVal row As Long) As String
    Dim first As Long, last As Long, email As Long

    first = CrownColumnNamed(ws, columns, "First Name")
    last = CrownColumnNamed(ws, columns, "Last Name")
    email = CrownColumnNamed(ws, columns, "E-mail")

    If email = 0 Then email = CrownColumnNamed(ws, columns, "Email")

    If first > 0 Then CrownWhoIsOnRow = Trim$(CStr(ws.Cells(row, first).value))
    If last > 0 Then CrownWhoIsOnRow = Trim$(CrownWhoIsOnRow & " " & CStr(ws.Cells(row, last).value))

    If email > 0 And Len(Trim$(CStr(ws.Cells(row, email).value))) > 0 Then
        CrownWhoIsOnRow = Trim$(CrownWhoIsOnRow & "   " & CStr(ws.Cells(row, email).value))
    End If

    If Len(Trim$(CrownWhoIsOnRow)) = 0 Then CrownWhoIsOnRow = "row " & row
End Function

' ---------------------------------------------------------------------
' 5. Handing it to the tool
' ---------------------------------------------------------------------

Private Function CrownWriteTemp(ByVal csv As String, ByVal prefix As String) As String
    Dim stream As Object
    Dim path As String

    path = Environ$("TEMP") & "\" & prefix & Format$(Now, "yyyymmdd-hhnnss") & ".csv"

    ' Written through a stream rather than Print #, so a name with an
    ' accent in it arrives as the name and not as rubbish.
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText csv
    stream.SaveToFile path, 2
    stream.Close

    CrownWriteTemp = path
End Function

' Your own import, unchanged. ImportquoteToAlloutputsheet takes its file
' from the ImportedFilePath global rather than from its argument, which is
' what lets this point it at a file nobody picked by hand.
Private Sub CrownHandToTool(ByVal path As String)
    ImportedFilePath = path

    ImportquoteToAlloutputsheet ThisWorkbook.Sheets(1)

    On Error Resume Next
    ThisWorkbook.Sheets("Edit Data").Activate
    On Error GoTo 0

    RetrieveDataByRowNumber
End Sub
