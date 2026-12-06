Attribute VB_Name = "LivePollResults"
' =====================================================================
'  Live poll results for PowerPoint (Windows)
'  Updates the "LP_" shapes on the results slide every few seconds
'  while the slide show is on that slide. Nothing else in the deck
'  is touched.
'
'  Starts by itself when the results slide comes up. If it does not,
'  click the small status line at the bottom left of the slide.
'
'  To test outside the slide show: select the results slide, press
'  Alt+F8, choose TestLiveResults, and click Run.
' =====================================================================
Option Explicit

' ---- Settings --------------------------------------------------------
Private Const API_URL As String = "https://anzpmwtduvzkijywecgs.supabase.co/rest/v1/rpc/poll_totals_text"
Private Const API_KEY As String = "sb_publishable_4MU_G2cRL2rc8F5n9wNeZQ_WVKJ0wUG"   ' public key; can only read totals
Private Const POLL_NAME As String = "micromanagement"
Private Const REFRESH_SECONDS As Double = 3
Private Const TIMEOUT_SECONDS As Double = 8
' ---------------------------------------------------------------------

#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private mRunning As Boolean
Private mStop As Boolean
Private mLastGood As Date

' PowerPoint calls this automatically on every slide change in the show.
Public Sub OnSlideShowPageChange(ByVal SSW As SlideShowWindow)
    On Error Resume Next
    If HasLiveShapes(SSW.View.Slide) Then StartLiveResults
End Sub

' PowerPoint calls this automatically when the show ends.
Public Sub OnSlideShowTerminate(ByVal SSW As SlideShowWindow)
    mStop = True
End Sub

' Main loop. Runs while the results slide is on screen in the show.
Public Sub StartLiveResults()
    Dim sld As Slide
    Dim t As Single
    If mRunning Then Exit Sub
    mRunning = True
    mStop = False
    On Error GoTo Finish
    Do
        Set sld = CurrentShowSlide()
        If sld Is Nothing Then Exit Do
        If Not HasLiveShapes(sld) Then Exit Do
        RefreshSlide sld
        t = Timer
        Do While SecondsSince(t) < REFRESH_SECONDS
            DoEvents
            If mStop Then Exit Do
            Sleep 50
        Loop
        If mStop Then Exit Do
    Loop
Finish:
    mRunning = False
End Sub

' Day-before check: refreshes the selected slide once outside the show.
Public Sub TestLiveResults()
    Dim sld As Slide
    Dim body As String
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    On Error GoTo 0
    If sld Is Nothing Then
        MsgBox "Select the live results slide first.", vbExclamation
        Exit Sub
    End If
    If Not HasLiveShapes(sld) Then
        MsgBox "This slide does not have the live results shapes.", vbExclamation
        Exit Sub
    End If
    If FetchTotals(body) Then
        ApplyTotals sld, body
        SetText sld, "LP_Status", "Click here to start live results"
        MsgBox "Connected. The slide now shows the current totals." & vbCrLf & vbCrLf & body, vbInformation
    Else
        MsgBox "Could not reach the poll. Check the internet connection, then open the status page to confirm the database is awake.", vbExclamation
    End If
End Sub

' ---------------------------------------------------------------------

Private Sub RefreshSlide(ByVal sld As Slide)
    Dim body As String
    If FetchTotals(body) Then
        ApplyTotals sld, body
        mLastGood = Now
        SetText sld, "LP_Status", "Live " & ChrW(183) & " updated " & Format$(Now, "h:mm:ss AM/PM")
    ElseIf mLastGood = 0 Then
        SetText sld, "LP_Status", "Cannot reach the poll yet. Retrying..."
    Else
        SetText sld, "LP_Status", "Connection lost. Showing results from " & Format$(mLastGood, "h:mm:ss AM/PM") & ". Retrying..."
    End If
End Sub

' Asks the database for the totals. Returns False on any problem, never hangs.
Private Function FetchTotals(ByRef body As String) As Boolean
    Dim http As Object
    Dim t As Single
    On Error GoTo Failed
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "POST", API_URL, True
    http.setRequestHeader "apikey", API_KEY
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader "Cache-Control", "no-cache"
    http.send "{""p_slug"":""" & POLL_NAME & """}"
    t = Timer
    Do While http.readyState <> 4
        DoEvents
        Sleep 20
        If SecondsSince(t) > TIMEOUT_SECONDS Then
            http.abort
            GoTo Failed
        End If
    Loop
    If http.Status = 200 Then
        body = http.responseText
        If InStr(1, body, "voters=", vbBinaryCompare) > 0 Then FetchTotals = True
    End If
    Exit Function
Failed:
    FetchTotals = False
End Function

' body looks like: voters=63;session=1;s1=39,54,86,73;s2=78,103,56,15
Private Sub ApplyTotals(ByVal sld As Slide, ByVal body As String)
    Dim parts() As String
    Dim kv() As String
    Dim i As Long
    Dim k As String
    Dim v As String
    Dim voters As String
    Dim session As Long

    body = Replace(body, """", "")
    body = Replace(body, vbCr, "")
    body = Replace(body, vbLf, "")
    parts = Split(body, ";")
    session = 1
    For i = LBound(parts) To UBound(parts)
        kv = Split(parts(i), "=")
        If UBound(kv) = 1 Then
            k = Trim$(kv(0))
            v = Trim$(kv(1))
            If k = "voters" Then
                voters = v
            ElseIf k = "session" Then
                If IsNumeric(v) Then session = CLng(v)
            ElseIf Len(k) >= 2 And Left$(k, 1) = "s" And IsNumeric(Mid$(k, 2)) Then
                ApplySection sld, CLng(Mid$(k, 2)), v
            End If
        End If
    Next i

    If Len(voters) > 0 Then
        SetText sld, "LP_Voters", voters
        If voters = "1" Then
            k = "response"
        Else
            k = "responses"
        End If
        If session > 1 Then k = k & " " & ChrW(183) & " session " & session
        SetText sld, "LP_VotersLabel", k
    End If
End Sub

Private Sub ApplySection(ByVal sld As Slide, ByVal n As Long, ByVal list As String)
    Dim c() As String
    Dim counts(1 To 4) As Double
    Dim total As Double
    Dim maxC As Double
    Dim i As Long
    Dim frac As Double
    Dim bar As Shape
    Dim track As Shape
    Dim prefix As String

    prefix = "LP_S" & n & "_"
    c = Split(list, ",")
    For i = 0 To UBound(c)
        If i > 3 Then Exit For
        counts(i + 1) = Val(c(i))
        total = total + counts(i + 1)
        If counts(i + 1) > maxC Then maxC = counts(i + 1)
    Next i

    For i = 1 To 4
        Set bar = GetShape(sld, prefix & "Bar" & i)
        Set track = GetShape(sld, prefix & "Track" & i)
        If Not bar Is Nothing And Not track Is Nothing Then
            If total > 0 Then frac = counts(i) / total Else frac = 0
            If frac <= 0 Then
                bar.Visible = msoFalse
            Else
                bar.Left = track.Left
                bar.Top = track.Top
                bar.Height = track.Height
                bar.Width = track.Width * frac
                bar.Visible = msoTrue
            End If
            If maxC > 0 And counts(i) = maxC Then
                bar.Fill.ForeColor.RGB = RGB(179, 38, 30)
            Else
                bar.Fill.ForeColor.RGB = RGB(11, 61, 107)
            End If
        End If
        SetTwoPart sld, prefix & "Val" & i, Pct(counts(i), total) & "%", " (" & counts(i) & ")", 22, 16, False
    Next i

    ' Headline: share of answers that were Sometimes or Often (answers 3 and 4)
    SetTwoPart sld, prefix & "Headline", Pct(counts(3) + counts(4), total) & "%", " answered Sometimes or Often", 36, 18, True
    If total = 1 Then
        SetText sld, prefix & "Note", "1 answer across 4 questions"
    Else
        SetText sld, prefix & "Note", total & " answers across 4 questions"
    End If
End Sub

' ---------------------------------------------------------------------

Private Function Pct(ByVal part As Double, ByVal total As Double) As Long
    If total <= 0 Then
        Pct = 0
    Else
        Pct = Int(part / total * 100 + 0.5)
    End If
End Function

Private Function SecondsSince(ByVal t As Single) As Double
    SecondsSince = Timer - t
    If SecondsSince < 0 Then SecondsSince = SecondsSince + 86400   ' passed midnight
End Function

Private Function CurrentShowSlide() As Slide
    On Error Resume Next
    If SlideShowWindows.Count = 0 Then Exit Function
    Set CurrentShowSlide = SlideShowWindows(1).View.Slide
End Function

Private Function HasLiveShapes(ByVal sld As Slide) As Boolean
    HasLiveShapes = Not GetShape(sld, "LP_S1_Bar1") Is Nothing
End Function

Private Function GetShape(ByVal sld As Slide, ByVal shapeName As String) As Shape
    On Error Resume Next
    Set GetShape = sld.Shapes(shapeName)
    On Error GoTo 0
End Function

' Replaces the text but keeps the shape's existing font and color.
Private Sub SetText(ByVal sld As Slide, ByVal shapeName As String, ByVal newText As String)
    Dim shp As Shape
    Set shp = GetShape(sld, shapeName)
    If shp Is Nothing Then Exit Sub
    If shp.TextFrame.TextRange.Text <> newText Then shp.TextFrame.TextRange.Text = newText
End Sub

' Writes "big part" + "small part" with two sizes (for example "34%" and " (86)").
Private Sub SetTwoPart(ByVal sld As Slide, ByVal shapeName As String, ByVal bigText As String, _
                       ByVal smallText As String, ByVal bigSize As Single, ByVal smallSize As Single, _
                       ByVal headline As Boolean)
    Dim shp As Shape
    Dim tr As TextRange
    Set shp = GetShape(sld, shapeName)
    If shp Is Nothing Then Exit Sub
    Set tr = shp.TextFrame.TextRange
    If tr.Text = bigText & smallText Then Exit Sub
    tr.Text = bigText & smallText
    With tr.Characters(1, Len(bigText)).Font
        .Name = "Arial"
        .Size = bigSize
        .Bold = msoTrue
        If headline Then .Color.RGB = RGB(179, 38, 30) Else .Color.RGB = RGB(26, 26, 26)
    End With
    With tr.Characters(Len(bigText) + 1, Len(smallText)).Font
        .Name = "Arial"
        .Size = smallSize
        .Bold = msoFalse
        If headline Then .Color.RGB = RGB(26, 26, 26) Else .Color.RGB = RGB(51, 51, 51)
    End With
End Sub
