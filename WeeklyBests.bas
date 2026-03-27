' ============================================================
' DartConnect Weekly Best Awards Generator
' ============================================================
' HOW TO USE:
'   1. Open this macro-enabled workbook (.xlsm)
'   2. Click the "Generate Weekly Bests" button on the Home sheet
'   3. Select that week's DartConnect export (.xlsx) when prompted
'   4. The "Weekly Bests" sheet will be created/updated with results
' ============================================================

Option Explicit

' -----------------------------------------------------------
' Helper: insert a new Double value into a top-3 sorted list (highest first).
' -----------------------------------------------------------
Sub UpdateTop3D(newVal As Double, newName As String, newTeam As String, _
                vals() As Double, names() As String, teams() As String)
    Dim k  As Integer
    Dim tv As Double
    Dim tn As String
    Dim tt As String

    If newVal > vals(2) Then
        vals(2) = newVal: names(2) = newName: teams(2) = newTeam
        For k = 2 To 1 Step -1
            If vals(k) > vals(k - 1) Then
                tv = vals(k - 1): vals(k - 1) = vals(k): vals(k) = tv
                tn = names(k - 1): names(k - 1) = names(k): names(k) = tn
                tt = teams(k - 1): teams(k - 1) = teams(k): teams(k) = tt
            Else
                Exit For
            End If
        Next k
    End If
End Sub

' -----------------------------------------------------------
' Helper: same as above but for Long values (HDO).
' -----------------------------------------------------------
Sub UpdateTop3L(newVal As Long, newName As String, newTeam As String, _
                vals() As Long, names() As String, teams() As String)
    Dim k  As Integer
    Dim tv As Long
    Dim tn As String
    Dim tt As String

    If newVal > vals(2) Then
        vals(2) = newVal: names(2) = newName: teams(2) = newTeam
        For k = 2 To 1 Step -1
            If vals(k) > vals(k - 1) Then
                tv = vals(k - 1): vals(k - 1) = vals(k): vals(k) = tv
                tn = names(k - 1): names(k - 1) = names(k): names(k) = tn
                tt = teams(k - 1): teams(k - 1) = teams(k): teams(k) = tt
            Else
                Exit For
            End If
        Next k
    End If
End Sub

' -----------------------------------------------------------
' Helper: write a bold section heading to the sheet.
' -----------------------------------------------------------
Sub WriteHeading(ws As Worksheet, r As Integer, label As String)
    ws.Cells(r, 1).Value = label
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 12
End Sub

' -----------------------------------------------------------
' Helper: write a labelled top-3 Double block (e.g. 1DA).
' r is ByRef so the caller's row counter advances automatically.
' -----------------------------------------------------------
Sub WriteBlock3D(ws As Worksheet, ByRef r As Integer, label As String, _
                 vals() As Double, names() As String, teams() As String)
    Dim j           As Integer
    Dim ordinals(2) As String

    ordinals(0) = "1st": ordinals(1) = "2nd": ordinals(2) = "3rd"

    ws.Cells(r, 1).Value = label
    ws.Cells(r, 1).Font.Italic = True
    r = r + 1

    For j = 0 To 2
        If names(j) <> "" Then
            ws.Cells(r, 1).Value = "  " & ordinals(j)
            ws.Cells(r, 2).Value = names(j)
            ws.Cells(r, 3).Value = teams(j)
            ws.Cells(r, 4).Value = Round(vals(j), 2)
            r = r + 1
        End If
    Next j
    r = r + 1   ' blank spacer line
End Sub

' -----------------------------------------------------------
' Helper: write a labelled top-3 Long block (e.g. HDO).
' r is ByRef so the caller's row counter advances automatically.
' -----------------------------------------------------------
Sub WriteBlock3L(ws As Worksheet, ByRef r As Integer, label As String, _
                 vals() As Long, names() As String, teams() As String)
    Dim j           As Integer
    Dim hasAny      As Boolean
    Dim ordinals(2) As String

    ordinals(0) = "1st": ordinals(1) = "2nd": ordinals(2) = "3rd"

    ws.Cells(r, 1).Value = label
    ws.Cells(r, 1).Font.Italic = True
    r = r + 1

    hasAny = False
    For j = 0 To 2
        If names(j) <> "" And vals(j) > 0 Then
            hasAny = True
            ws.Cells(r, 1).Value = "  " & ordinals(j)
            ws.Cells(r, 2).Value = names(j)
            ws.Cells(r, 3).Value = teams(j)
            ws.Cells(r, 4).Value = vals(j)
            r = r + 1
        End If
    Next j

    If Not hasAny Then
        ws.Cells(r, 1).Value = "  No checkouts recorded this week"
        r = r + 1
    End If
    r = r + 1   ' blank spacer line
End Sub

' -----------------------------------------------------------
' Main macro — entry point
' -----------------------------------------------------------
Sub GenerateWeeklyBests()

    ' ----- Variable declarations -----
    Dim selectedFile As Variant
    Dim sourceWb     As Workbook
    Dim sourceWs     As Worksheet
    Dim resultsWs    As Worksheet
    Dim filePath     As String
    Dim fileName     As String
    Dim lastRow      As Long
    Dim i            As Long
    Dim row          As Integer
    Dim hasJunior    As Boolean

    ' Per-row variables
    Dim gender       As String
    Dim lastName     As String
    Dim firstName    As String
    Dim teamName     As String
    Dim fullName     As String
    Dim dartsThrown  As Long
    Dim pointsScored As Long
    Dim oneDA        As Double
    Dim hdo          As Variant

    ' Top-3 arrays — 1DA (Double) per gender
    Dim mAvgVals(2) As Double, mAvgNames(2) As String, mAvgTeams(2) As String
    Dim fAvgVals(2) As Double, fAvgNames(2) As String, fAvgTeams(2) As String
    Dim uAvgVals(2) As Double, uAvgNames(2) As String, uAvgTeams(2) As String

    ' Top-3 arrays — HDO (Long) per gender
    Dim mHDOVals(2) As Long, mHDONames(2) As String, mHDOTeams(2) As String
    Dim fHDOVals(2) As Long, fHDONames(2) As String, fHDOTeams(2) As String
    Dim uHDOVals(2) As Long, uHDONames(2) As String, uHDOTeams(2) As String

    ' ----- Open file picker -----
    ' GetOpenFilename works on both Mac and Windows (FileDialog does not work on Mac).
    ' The FileFilter parameter is ignored on Mac, so we use conditional compilation.
    #If Mac Then
        selectedFile = Application.GetOpenFilename( _
            Title:="Select DartConnect Weekly Export File (.xlsx)")
    #Else
        selectedFile = Application.GetOpenFilename( _
            FileFilter:="Excel Files (*.xlsx; *.xlsm; *.xls), *.xlsx; *.xlsm; *.xls", _
            Title:="Select DartConnect Weekly Export File")
    #End If
    If selectedFile = False Then Exit Sub
    filePath = CStr(selectedFile)

    ' Extract filename without extension for the output title
    fileName = Mid(filePath, InStrRev(filePath, Application.PathSeparator) + 1)
    If InStr(fileName, ".") > 0 Then
        fileName = Left(fileName, InStrRev(fileName, ".") - 1)
    End If

    ' ----- Open source file (read-only) -----
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set sourceWb = Workbooks.Open(filePath, ReadOnly:=True)
    Set sourceWs = sourceWb.Sheets(1)
    lastRow = sourceWs.Cells(sourceWs.Rows.Count, 1).End(xlUp).Row

    hasJunior = False

    ' ----- Process each player row -----
    ' Column layout: A=Last, B=First, C=Gender, D=Team,
    '                E=Darts Thrown, F=Points Scored, G=1DA (formula), H=3DA, I=HDO
    For i = 2 To lastRow
        lastName     = sourceWs.Cells(i, 1).Value
        firstName    = sourceWs.Cells(i, 2).Value
        gender       = Trim(sourceWs.Cells(i, 3).Value)
        teamName     = sourceWs.Cells(i, 4).Value
        dartsThrown  = sourceWs.Cells(i, 5).Value
        pointsScored = sourceWs.Cells(i, 6).Value
        hdo          = sourceWs.Cells(i, 9).Value
        fullName     = firstName & " " & lastName

        ' Compute 1DA directly — column G stores a formula string, not a number
        If dartsThrown > 0 Then
            oneDA = pointsScored / dartsThrown
        Else
            oneDA = 0
        End If

        Select Case gender
            Case "M"
                Call UpdateTop3D(oneDA, fullName, teamName, mAvgVals, mAvgNames, mAvgTeams)
                If IsNumeric(hdo) And hdo <> "" Then
                    Call UpdateTop3L(CLng(hdo), fullName, teamName, mHDOVals, mHDONames, mHDOTeams)
                End If
            Case "F"
                Call UpdateTop3D(oneDA, fullName, teamName, fAvgVals, fAvgNames, fAvgTeams)
                If IsNumeric(hdo) And hdo <> "" Then
                    Call UpdateTop3L(CLng(hdo), fullName, teamName, fHDOVals, fHDONames, fHDOTeams)
                End If
            Case "U"
                hasJunior = True
                Call UpdateTop3D(oneDA, fullName, teamName, uAvgVals, uAvgNames, uAvgTeams)
                If IsNumeric(hdo) And hdo <> "" Then
                    Call UpdateTop3L(CLng(hdo), fullName, teamName, uHDOVals, uHDONames, uHDOTeams)
                End If
        End Select
    Next i

    sourceWb.Close SaveChanges:=False

    ' ----- Create or clear the Weekly Bests sheet -----
    On Error Resume Next
    Set resultsWs = ThisWorkbook.Sheets("Weekly Bests")
    On Error GoTo 0

    If resultsWs Is Nothing Then
        Set resultsWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        resultsWs.Name = "Weekly Bests"
    Else
        resultsWs.Cells.Clear
    End If

    ' ----- Write results to the sheet -----
    row = 1
    With resultsWs
        ' Title
        .Cells(row, 1).Value = "Weekly Best Awards — " & fileName
        .Cells(row, 1).Font.Bold = True
        .Cells(row, 1).Font.Size = 14
        row = row + 2

        ' Men
        Call WriteHeading(resultsWs, row, "MEN'S AWARDS")
        row = row + 1
        Call WriteBlock3D(resultsWs, row, "Highest Average (1DA)", mAvgVals, mAvgNames, mAvgTeams)
        Call WriteBlock3L(resultsWs, row, "Highest Checkout (HDO)", mHDOVals, mHDONames, mHDOTeams)

        ' Women
        Call WriteHeading(resultsWs, row, "WOMEN'S AWARDS")
        row = row + 1
        Call WriteBlock3D(resultsWs, row, "Highest Average (1DA)", fAvgVals, fAvgNames, fAvgTeams)
        Call WriteBlock3L(resultsWs, row, "Highest Checkout (HDO)", fHDOVals, fHDONames, fHDOTeams)

        ' Juniors (only if U players appear in the data)
        If hasJunior Then
            Call WriteHeading(resultsWs, row, "JUNIOR AWARDS")
            row = row + 1
            Call WriteBlock3D(resultsWs, row, "Highest Average (1DA)", uAvgVals, uAvgNames, uAvgTeams)
            Call WriteBlock3L(resultsWs, row, "Highest Checkout (HDO)", uHDOVals, uHDONames, uHDOTeams)
        End If

        .Columns("A:D").AutoFit
    End With

    resultsWs.Activate
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Done! Weekly Bests have been generated on the 'Weekly Bests' sheet.", _
           vbInformation, "DartConnect Weekly Best Awards"

End Sub
