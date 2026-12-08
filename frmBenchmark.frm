VERSION 5.00
Begin VB.Form frmBenchmark 
   Caption         =   "JSonFast & JSonWrite - Benchmarks & Tests"
   ClientHeight    =   7335
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11055
   LinkTopic       =   "Form1"
   ScaleHeight     =   7335
   ScaleWidth      =   11055
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCopy 
      Caption         =   "Copy Output"
      Height          =   495
      Left            =   240
      TabIndex        =   5
      Top             =   3360
      Width           =   2655
   End
   Begin VB.CommandButton cmdBenchFiles 
      Caption         =   "4. Benchmark Local .json Files"
      Height          =   495
      Left            =   240
      TabIndex        =   4
      Top             =   2400
      Width           =   2655
   End
   Begin VB.CommandButton cmdBenchWrite 
      Caption         =   "3. Write Speed Benchmark"
      Height          =   495
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   2655
   End
   Begin VB.CommandButton cmdBenchParse 
      Caption         =   "2. Parse Speed Benchmark"
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   2655
   End
   Begin VB.CommandButton cmdVerify 
      Caption         =   "1. Run Edge-Case && Parity Tests"
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   2655
   End
   Begin VB.TextBox txtLog 
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6855
      Left            =   3120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   240
      Width           =   7695
   End
End
Attribute VB_Name = "frmBenchmark"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub SetButtonsEnabled(ByVal bEnabled As Boolean)
    cmdVerify.Enabled = bEnabled
    cmdBenchParse.Enabled = bEnabled
    cmdBenchWrite.Enabled = bEnabled
    cmdBenchFiles.Enabled = bEnabled
    cmdCopy.Enabled = bEnabled
    Screen.MousePointer = IIf(bEnabled, vbDefault, vbHourglass)
End Sub

Private Function ElapsedSec(ByVal tStart As Single) As Double
    Dim d As Double
    d = CDbl(Timer) - CDbl(tStart)
    If d < 0# Then d = d + 86400#
    If d < 0.0001 Then d = 0.0001
    ElapsedSec = d
End Function

Private Function IdeNotice() As String
    If App.LogMode = 0 Then
        IdeNotice = "Note: Running in VB6 IDE (P-Code). Compile to native EXE with optimizations for real speed." & vbCrLf & vbCrLf
    End If
End Function

Private Sub CheckTest(ByRef sLog As String, ByRef bAllPass As Boolean, ByVal sName As String, ByVal bPassed As Boolean)
    If bPassed Then
        sLog = sLog & "[PASS] " & sName & vbCrLf
    Else
        sLog = sLog & "[FAIL] " & sName & vbCrLf
        bAllPass = False
    End If
End Sub

' -------------------------------------------------------------------------
' 1. Edge-case, strict mode, and round-trip parity test suite
' -------------------------------------------------------------------------
Private Sub cmdVerify_Click()
    Dim jw As JSonWrite
    Dim jf As JSonFast
    Dim sJson As String
    Dim bUtf8() As Byte
    Dim sLog As String
    Dim bAllPass As Boolean

    On Error GoTo ErrHandler
    SetButtonsEnabled False

    Set jw = New JSonWrite
    Set jf = New JSonFast
    jf.Strict = True
    bAllPass = True

    sLog = "=== JSONFAST & JSONWRITE TEST SUITE ===" & vbCrLf & vbCrLf

    ' 1. Streaming builder + strict round-trip parse
    jw.BeginObject
        jw.Add "title", "Quote ""Test"" & Slash \ End\\"
        jw.Add "smallDec", 0.5
        jw.Add "negDec", -0.25
        jw.Add "flagTrue", True
        jw.Add "flagFalse", False
        jw.Add "nothing", Null
        jw.Add "stamp", DateSerial(2026, 11, 11) + TimeSerial(12, 0, 0)
        jw.WriteKey "emptyObj"
        jw.BeginObject
        jw.EndObject
        jw.WriteKey "tags"
        jw.BeginArray
            jw.AddValue "alpha"
            jw.AddValue 42
            jw.AddValue Array()
        jw.EndArray
    jw.EndObject

    sJson = jw.ToString()
    jf.Parse sJson

    CheckTest sLog, bAllPass, "Streaming Strict Parse", (jf.Count > 0)
    CheckTest sLog, bAllPass, "Escaped Quotes & Slashes", (jf("title") = "Quote ""Test"" & Slash \ End\\")
    CheckTest sLog, bAllPass, "Leading Zero Decimal (0.5)", (InStr(sJson, """smallDec"":0.5") > 0 And jf.ItemAsDouble("smallDec") = 0.5)
    CheckTest sLog, bAllPass, "Negative Decimal (-0.25)", (InStr(sJson, """negDec"":-0.25") > 0 And jf.ItemAsDouble("negDec") = -0.25)
    CheckTest sLog, bAllPass, "Boolean True / False", (jf.ItemAsBoolean("flagTrue") = True And jf.ItemAsBoolean("flagFalse") = False)
    CheckTest sLog, bAllPass, "Null Value", (jf("nothing") = "null")
    CheckTest sLog, bAllPass, "Empty Object & Array", (jf.GetRaw("emptyObj") = "{}" And jf.GetRaw("tags/2") = "[]")
    CheckTest sLog, bAllPass, "ISO Date Round-Trip", (Year(jf.ItemAsDate("stamp", False)) = 2026)

    ' 2. ToUtf8Bytes -> ParseBytes round-trip
    bUtf8 = jw.ToUtf8Bytes()
    jf.ParseBytes bUtf8
    CheckTest sLog, bAllPass, "ToUtf8Bytes -> ParseBytes", (jf("tags/0") = "alpha" And jf.ItemAsLong("tags/1") = 42)

    ' 3. 2D key-value Variant array + nested 1D array via Serialize()
    Dim arrObj(0 To 1, 0 To 2) As Variant
    arrObj(0, 0) = "user": arrObj(1, 0) = "Alvin"
    arrObj(0, 1) = "scores": arrObj(1, 1) = Array(10, 20, 30)
    arrObj(0, 2) = "active": arrObj(1, 2) = True

    sJson = jw.Serialize(arrObj)
    jf.Parse sJson
    CheckTest sLog, bAllPass, "2D Array Object Serialize", (jf("user") = "Alvin" And jf.ItemAsLong("scores/2") = 30)

    ' 4. Late-bound Scripting.Dictionary serialize
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "service", "registry"
    dict.Add "nested", arrObj

    sJson = jw.Serialize(dict)
    jf.Parse sJson
    CheckTest sLog, bAllPass, "Dictionary + Nested 2D Array", (jf("service") = "registry" And jf("nested/user") = "Alvin")

    ' 5. Typed streaming methods, integer boundaries, \u00XX & surrogates
    Dim sCtrl As String
    sCtrl = "Tab:" & vbTab & "Nul:" & ChrW$(0) & "UnitSep:" & ChrW$(31) & "Surr:" & ChrW$(&HD83D) & ChrW$(&HDE00)

    jw.Clear
    jw.BeginObject
        jw.AddString "str", sCtrl
        jw.AddLong "zero", 0&
        jw.AddLong "negLong", -42&
        jw.AddLong "minLong", &H80000000
        jw.AddLong "maxLong", 2147483647
        jw.AddBoolean "boolT", True
        jw.AddBoolean "boolF", False
        jw.AddNull "nil"
        jw.RefreshTimeZone
        jw.Add "cachedDate", DateSerial(2026, 11, 13) + TimeSerial(15, 30, 0)
    jw.EndObject

    sJson = jw.ToString()
    jf.Parse sJson

    CheckTest sLog, bAllPass, "Typed AddString + \u00XX + Surrogate", (jf("str") = sCtrl)
    CheckTest sLog, bAllPass, "Typed AddLong Boundaries", _
        (jf.ItemAsLong("zero") = 0& And jf.ItemAsLong("negLong") = -42& And _
         jf.ItemAsLong("minLong") = &H80000000 And jf.ItemAsLong("maxLong") = 2147483647)
    CheckTest sLog, bAllPass, "Typed AddBoolean & AddNull", _
        (jf.ItemAsBoolean("boolT") = True And jf.ItemAsBoolean("boolF") = False And jf("nil") = "null")
    CheckTest sLog, bAllPass, "Cached TimeZone Date", (Year(jf.ItemAsDate("cachedDate", False)) = 2026)

    ' 6. VBA.Collection serialization
    Dim col As New Collection
    col.Add "first"
    col.Add 99
    col.Add False
    sJson = jw.Serialize(col)
    jf.Parse sJson
    CheckTest sLog, bAllPass, "VBA.Collection Serialize", (jf.GetArrayCount("") = 3 And jf("0") = "first" And jf.ItemAsLong("1") = 99)

    ' 7. AddRaw, WriteRawJson, and EscapeForwardSlash
    jw.Clear
    CheckTest sLog, bAllPass, "EscapeForwardSlash Default False", (Not jw.EscapeForwardSlash)
    jw.BeginObject
        jw.AddString "url", "https://example.com/a/b"
        jw.AddRaw "meta", "{""v"":1,""arr"":[2,3]}"
        jw.WriteKey "rawArr"
        jw.BeginArray
            jw.WriteRawJson "{""k"":true}"
        jw.EndArray
    jw.EndObject
    sJson = jw.ToString()
    CheckTest sLog, bAllPass, "Unescaped Slashes & Raw JSON", _
        (InStr(sJson, """url"":""https://example.com/a/b""") > 0 And InStr(sJson, """rawArr"":[{""k"":true}]") > 0)

    jw.EscapeForwardSlash = True
    jw.Clear
    jw.BeginObject
        jw.AddString "url", "https://example.com/a"
    jw.EndObject
    CheckTest sLog, bAllPass, "EscapeForwardSlash = True", (InStr(jw.ToString(), "https:\/\/example.com\/a") > 0)
    jw.EscapeForwardSlash = False

    ' 8. Strict mode error checks & LastErrorContext
    Dim bErrComma As Boolean
    Dim bErrTrail As Boolean
    On Error Resume Next
    jf.Strict = True
    jf.Parse "{""a"":1,}"
    bErrComma = (Err.Number <> 0 And Len(jf.LastErrorContext) > 0)
    Err.Clear
    jf.Parse "{""a"":1} extra"
    bErrTrail = (Err.Number <> 0)
    Err.Clear
    On Error GoTo ErrHandler
    CheckTest sLog, bAllPass, "Strict Trailing Comma & EOF Checks", (bErrComma And bErrTrail)

    ' 9. CompareMode, nested GetRaw, Clear / TrimExcess
    jf.Strict = False
    jf.Parse "{""Name"":""CaseTest"",""sub"":{""nested"":[1,2]}}"
    jf.CompareMode = vbBinaryCompare
    CheckTest sLog, bAllPass, "CompareMode (vbBinaryCompare)", _
        (jf.Exists("Name") And Not jf.Exists("name"))
    jf.CompareMode = vbTextCompare
    CheckTest sLog, bAllPass, "Nested GetRaw Container", (jf.GetRaw("sub") = "{""nested"":[1,2]}")

    jf.Clear
    jf.TrimExcess
    jw.Clear
    jw.TrimExcess
    CheckTest sLog, bAllPass, "Clear & TrimExcess", (jf.Count = 0 And jw.Length = 0)

    sLog = sLog & vbCrLf & "----------------------------------------------" & vbCrLf & _
           IIf(bAllPass, "ALL TESTS PASSED.", "SOME TESTS FAILED - CHECK ABOVE.")
    txtLog.Text = sLog
    SetButtonsEnabled True
    Exit Sub

ErrHandler:
    txtLog.Text = sLog & vbCrLf & "Error #" & Err.Number & ": " & Err.Description
    SetButtonsEnabled True
End Sub

' -------------------------------------------------------------------------
' 2. Self-contained parse speed benchmark (generates payloads in memory)
' -------------------------------------------------------------------------
Private Sub cmdBenchParse_Click()
    Dim jw As JSonWrite
    Dim jf As JSonFast
    Dim sLog As String
    Dim sLine As String

    On Error GoTo ErrHandler
    SetButtonsEnabled False

    Set jw = New JSonWrite
    Set jf = New JSonFast

    sLog = IdeNotice() & _
           "=== JSONFAST PARSE THROUGHPUT BENCHMARK ===" & vbCrLf & _
           "Payload (UTF-8 Bytes / String)  | Size (MB) | Runs | Elapsed  | Avg/Parse | Throughput" & vbCrLf & _
           "----------------------------------------------------------------------------------------" & vbCrLf

    txtLog.Text = IdeNotice() & "Generating payloads and running JSonFast parse benchmarks..."
    DoEvents

    sLine = RunParseTier(jw, jf, "~10 KB (100 recs)   - UTF-8", 100&, 500&, True)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLine = RunParseTier(jw, jf, "~10 KB (100 recs)   - String", 100&, 500&, False)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLine = RunParseTier(jw, jf, "~1 MB  (10k recs)   - UTF-8", 10000&, 25&, True)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLine = RunParseTier(jw, jf, "~1 MB  (10k recs)   - String", 10000&, 25&, False)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLine = RunParseTier(jw, jf, "~10 MB (100k recs)  - UTF-8", 100000&, 5&, True)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLine = RunParseTier(jw, jf, "~25 MB (250k recs)  - UTF-8", 250000&, 3&, True)
    sLog = sLog & sLine: txtLog.Text = sLog: DoEvents

    sLog = sLog & "----------------------------------------------------------------------------------------" & vbCrLf & _
           "Parse benchmark finished."
    txtLog.Text = sLog
    SetButtonsEnabled True
    Exit Sub

ErrHandler:
    txtLog.Text = sLog & vbCrLf & "Error #" & Err.Number & ": " & Err.Description
    SetButtonsEnabled True
End Sub

Private Function RunParseTier(ByRef jw As JSonWrite, ByRef jf As JSonFast, _
                              ByVal sLabel As String, ByVal lRecs As Long, ByVal lRuns As Long, _
                              ByVal bUtf8 As Boolean) As String
    Dim bData() As Byte
    Dim sData As String
    Dim lBytes As Long
    Dim dMB As Double
    Dim tStart As Single
    Dim dElapsed As Double
    Dim dAvgMs As Double
    Dim dRate As Double
    Dim i As Long

    ' Build payload with JSonWrite, then free builder memory before timing parser
    BuildRecordsPayload jw, lRecs
    If bUtf8 Then
        bData = jw.ToUtf8Bytes()
        lBytes = UBound(bData) - LBound(bData) + 1&
    Else
        sData = jw.ToString()
        lBytes = LenB(sData) \ 2&
    End If
    jw.Clear
    jw.TrimExcess

    ' Warm up parser buffers
    If bUtf8 Then
        jf.ParseBytes bData
    Else
        jf.Parse sData
    End If

    tStart = Timer
    If bUtf8 Then
        For i = 1 To lRuns
            jf.ParseBytes bData
        Next i
    Else
        For i = 1 To lRuns
            jf.Parse sData
        Next i
    End If
    dElapsed = ElapsedSec(tStart)

    dMB = lBytes / 1048576#
    dAvgMs = (dElapsed / lRuns) * 1000#
    dRate = (dMB * lRuns) / dElapsed

    RunParseTier = Left$(sLabel & Space$(31), 31) & " | " & _
                   Right$(Space$(9) & Format$(dMB, "0.0000"), 9) & " | " & _
                   Right$(Space$(4) & CStr(lRuns), 4) & " | " & _
                   Right$(Space$(7) & Format$(dElapsed, "0.000"), 7) & "s | " & _
                   Right$(Space$(7) & Format$(dAvgMs, "0.00"), 7) & "ms | " & _
                   Format$(dRate, "0.00") & " MB/s" & vbCrLf
End Function

' -------------------------------------------------------------------------
' 3. Write speed benchmark (10,000 records across all serialization modes)
' -------------------------------------------------------------------------
Private Sub cmdBenchWrite_Click()
    Dim jw As JSonWrite
    Dim jf As JSonFast
    Dim tStart As Single
    Dim dElapsed As Double
    Dim sJson As String
    Dim lBytes As Long, dMB As Double, dRate As Double
    Dim i As Long, lRuns As Long
    Dim sLog As String

    Const RECORD_COUNT As Long = 10000

    On Error GoTo ErrHandler
    SetButtonsEnabled False

    Set jw = New JSonWrite
    Set jf = New JSonFast

    txtLog.Text = IdeNotice() & "Running 10,000-record serialization benchmark..."
    DoEvents

    sLog = IdeNotice() & _
           "=== JSONWRITE THROUGHPUT BENCHMARK (10,000 RECORDS) ===" & vbCrLf & _
           "Mode                 | Runs | Size (MB) | Elapsed | Throughput" & vbCrLf & _
           "----------------------------------------------------------------" & vbCrLf

    ' 1. Streaming builder (Variant Add)
    lRuns = 25
    tStart = Timer
    For i = 1 To lRuns
        sJson = BuildRecordsStreaming(jw, RECORD_COUNT)
    Next i
    dElapsed = ElapsedSec(tStart)

    lBytes = LenB(sJson) \ 2&
    dMB = (lBytes / 1048576#) * lRuns
    dRate = dMB / dElapsed
    sLog = sLog & "Streaming Builder    | " & Right$("   " & lRuns, 4) & " | " & _
           Format$(lBytes / 1048576#, "0.0000") & "    | " & _
           Format$(dElapsed, "0.000") & "s  | " & Format$(dRate, "0.00") & " MB/s" & vbCrLf
    txtLog.Text = sLog: DoEvents
    sJson = ""

    ' 2. Typed streaming builder (AddLong / AddString / AddBoolean)
    lRuns = 25
    tStart = Timer
    For i = 1 To lRuns
        sJson = BuildRecordsStreamingTyped(jw, RECORD_COUNT)
    Next i
    dElapsed = ElapsedSec(tStart)

    lBytes = LenB(sJson) \ 2&
    dMB = (lBytes / 1048576#) * lRuns
    dRate = dMB / dElapsed
    sLog = sLog & "StreamBuilder (Typed)| " & Right$("   " & lRuns, 4) & " | " & _
           Format$(lBytes / 1048576#, "0.0000") & "    | " & _
           Format$(dElapsed, "0.000") & "s  | " & Format$(dRate, "0.00") & " MB/s" & vbCrLf
    txtLog.Text = sLog: DoEvents

    ' Verify output parses in strict mode
    jf.Strict = True
    jf.Parse sJson

    ' 3. Pre-built 2D Variant array -> Serialize
    Dim arrRecords() As Variant
    arrRecords = BuildRecords2DArray(RECORD_COUNT)

    lRuns = 25
    tStart = Timer
    For i = 1 To lRuns
        sJson = jw.Serialize(arrRecords)
    Next i
    dElapsed = ElapsedSec(tStart)

    lBytes = LenB(sJson) \ 2&
    dMB = (lBytes / 1048576#) * lRuns
    dRate = dMB / dElapsed
    sLog = sLog & "2D Variant Array     | " & Right$("   " & lRuns, 4) & " | " & _
           Format$(lBytes / 1048576#, "0.0000") & "    | " & _
           Format$(dElapsed, "0.000") & "s  | " & Format$(dRate, "0.00") & " MB/s" & vbCrLf
    txtLog.Text = sLog: DoEvents

    ' 4. Late-bound Scripting.Dictionary array -> Serialize
    Dim arrDicts() As Object
    arrDicts = BuildRecordsDictArray(RECORD_COUNT)

    lRuns = 10
    tStart = Timer
    For i = 1 To lRuns
        sJson = jw.Serialize(arrDicts)
    Next i
    dElapsed = ElapsedSec(tStart)

    lBytes = LenB(sJson) \ 2&
    dMB = (lBytes / 1048576#) * lRuns
    dRate = dMB / dElapsed
    sLog = sLog & "Scripting.Dictionary | " & Right$("   " & lRuns, 4) & " | " & _
           Format$(lBytes / 1048576#, "0.0000") & "    | " & _
           Format$(dElapsed, "0.000") & "s  | " & Format$(dRate, "0.00") & " MB/s" & vbCrLf

    sLog = sLog & "----------------------------------------------------------------" & vbCrLf & _
           "Strict round-trip check passed (" & jf.Count & " tokens verified)."
    txtLog.Text = sLog
    SetButtonsEnabled True
    Exit Sub

ErrHandler:
    txtLog.Text = sLog & vbCrLf & "Error #" & Err.Number & ": " & Err.Description
    SetButtonsEnabled True
End Sub

' -------------------------------------------------------------------------
' 4. Benchmark any .json files found in App.Path
' -------------------------------------------------------------------------
Private Sub cmdBenchFiles_Click()
    Dim jf As JSonFast
    Dim sFiles() As String
    Dim nFiles As Long
    Dim sName As String
    Dim sFullPath As String
    Dim hFile As Integer
    Dim bData() As Byte
    Dim lSize As Long
    Dim dMB As Double
    Dim lRuns As Long
    Dim tStart As Single
    Dim dElapsed As Double
    Dim dAvgMs As Double
    Dim dRate As Double
    Dim sLog As String
    Dim i As Long, j As Long

    On Error GoTo ErrHandler
    SetButtonsEnabled False

    sName = Dir$(App.Path & "\*.json")
    Do While LenB(sName) > 0
        nFiles = nFiles + 1
        ReDim Preserve sFiles(1 To nFiles)
        sFiles(nFiles) = sName
        sName = Dir$()
    Loop

    If nFiles = 0 Then
        txtLog.Text = "=== LOCAL .JSON FILE BENCHMARK ===" & vbCrLf & vbCrLf & _
                      "No .json files were found in:" & vbCrLf & _
                      App.Path & vbCrLf & vbCrLf & _
                      "Drop any .json files next to the EXE and click this button again," & vbCrLf & _
                      "or click '2. Parse Speed Benchmark' to benchmark generated payloads."
        SetButtonsEnabled True
        Exit Sub
    End If

    Set jf = New JSonFast
    sLog = IdeNotice() & _
           "=== JSONFAST LOCAL FILE THROUGHPUT BENCHMARK ===" & vbCrLf & _
           "File Name            | Size (MB) | Runs | Total Time | Avg/Parse | Throughput" & vbCrLf & _
           "---------------------------------------------------------------------------------" & vbCrLf
    txtLog.Text = IdeNotice() & "Benchmarking " & nFiles & " local .json file(s)..."
    DoEvents

    For i = 1 To nFiles
        sName = sFiles(i)
        sFullPath = App.Path & "\" & sName

        hFile = FreeFile
        Open sFullPath For Binary Access Read As #hFile
        lSize = LOF(hFile)
        If lSize > 0 Then
            ReDim bData(0 To lSize - 1&)
            Get #hFile, , bData
            Close #hFile

            dMB = lSize / 1048576#
            If dMB > 35# Then
                lRuns = 2
            ElseIf dMB > 10# Then
                lRuns = 5
            ElseIf dMB > 1# Then
                lRuns = 25
            Else
                lRuns = 500
            End If

            ' Warm up parser buffers
            jf.ParseBytes bData

            tStart = Timer
            For j = 1 To lRuns
                jf.ParseBytes bData
            Next j
            dElapsed = ElapsedSec(tStart)

            dAvgMs = (dElapsed / lRuns) * 1000#
            dRate = (dMB * lRuns) / dElapsed

            sLog = sLog & Left$(sName & Space$(20), 20) & " | " & _
                   Right$(Space$(9) & Format$(dMB, "0.0000"), 9) & " | " & _
                   Right$(Space$(4) & CStr(lRuns), 4) & " | " & _
                   Right$(Space$(9) & Format$(dElapsed, "0.000"), 9) & "s | " & _
                   Right$(Space$(7) & Format$(dAvgMs, "0.00"), 7) & "ms | " & _
                   Format$(dRate, "0.00") & " MB/s" & vbCrLf
        Else
            Close #hFile
            sLog = sLog & Left$(sName & Space$(20), 20) & " | (empty file skipped)" & vbCrLf
        End If

        txtLog.Text = sLog
        DoEvents
    Next i

    sLog = sLog & "---------------------------------------------------------------------------------" & vbCrLf & _
           "Local file benchmark finished."
    txtLog.Text = sLog
    SetButtonsEnabled True
    Exit Sub

ErrHandler:
    On Error Resume Next
    If hFile <> 0 Then Close #hFile
    txtLog.Text = sLog & vbCrLf & "Error #" & Err.Number & ": " & Err.Description
    SetButtonsEnabled True
End Sub

Private Sub cmdCopy_Click()
    If LenB(txtLog.Text) > 0 Then
        Clipboard.Clear
        Clipboard.SetText txtLog.Text
    End If
End Sub

' -------------------------------------------------------------------------
' Payload builders
' -------------------------------------------------------------------------
Private Sub BuildRecordsPayload(ByRef jw As JSonWrite, ByVal lCount As Long)
    Dim i As Long
    jw.Clear
    jw.BeginArray
    For i = 0 To lCount - 1&
        jw.BeginObject
            jw.AddLong "id", i
            jw.AddString "name", "User Record #" & i
            jw.AddString "email", "user" & i & "@example.com"
            jw.AddBoolean "active", ((i And 1&) = 0&)
            jw.Add "score", i * 1.25
        jw.EndObject
    Next i
    jw.EndArray
End Sub

Private Function BuildRecordsStreamingTyped(ByRef jw As JSonWrite, ByVal lCount As Long) As String
    BuildRecordsPayload jw, lCount
    BuildRecordsStreamingTyped = jw.ToString()
End Function

Private Function BuildRecordsStreaming(ByRef jw As JSonWrite, ByVal lCount As Long) As String
    Dim i As Long
    jw.Clear
    jw.BeginArray
    For i = 0 To lCount - 1&
        jw.BeginObject
            jw.Add "id", i
            jw.Add "name", "User Record #" & i
            jw.Add "email", "user" & i & "@example.com"
            jw.Add "active", ((i And 1&) = 0&)
            jw.Add "score", i * 1.25
        jw.EndObject
    Next i
    jw.EndArray
    BuildRecordsStreaming = jw.ToString()
End Function

Private Function BuildRecords2DArray(ByVal lCount As Long) As Variant()
    Dim arrOuter() As Variant
    Dim i As Long
    ReDim arrOuter(0 To lCount - 1&)
    For i = 0 To lCount - 1&
        Dim rec(0 To 1, 0 To 4) As Variant
        rec(0, 0) = "id":     rec(1, 0) = i
        rec(0, 1) = "name":   rec(1, 1) = "User Record #" & i
        rec(0, 2) = "email":  rec(1, 2) = "user" & i & "@example.com"
        rec(0, 3) = "active": rec(1, 3) = ((i And 1&) = 0&)
        rec(0, 4) = "score":  rec(1, 4) = i * 1.25
        arrOuter(i) = rec
    Next i
    BuildRecords2DArray = arrOuter
End Function

Private Function BuildRecordsDictArray(ByVal lCount As Long) As Object()
    Dim arrOuter() As Object
    Dim d As Object
    Dim i As Long
    ReDim arrOuter(0 To lCount - 1&)
    For i = 0 To lCount - 1&
        Set d = CreateObject("Scripting.Dictionary")
        d.Add "id", i
        d.Add "name", "User Record #" & i
        d.Add "email", "user" & i & "@example.com"
        d.Add "active", ((i And 1&) = 0&)
        d.Add "score", i * 1.25
        Set arrOuter(i) = d
    Next i
    BuildRecordsDictArray = arrOuter
End Function
