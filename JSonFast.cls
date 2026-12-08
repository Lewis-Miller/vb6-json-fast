VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "JSonFast"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Type TIME_ZONE_INFORMATION
    Bias As Long
    StandardName(0 To 31) As Integer
    StandardDate As SYSTEMTIME
    StandardBias As Long
    DaylightName(0 To 31) As Integer
    DaylightDate As SYSTEMTIME
    DaylightBias As Long
End Type

Private Declare Function GetTimeZoneInformation Lib "kernel32" (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long

' --- MICROSOFT C-RUNTIME VECTORIZED MEMORY SCANNERS ---
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (lpDest As Any, lpSource As Any, ByVal cbCopy As Long)
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpWideCharStrDst As Long, ByVal cchWideCharDst As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cchMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long

' --- CONSTANTS ---
Private Const CP_UTF8 As Long = 65001
Private Const MAX_DEPTH As Long = 512

' Token Type Enums
Public Enum TokenType
    TOK_NONE = 0
    TOK_OBJECT_OPEN = 1
    TOK_OBJECT_CLOSE = 2
    TOK_ARRAY_OPEN = 3
    TOK_ARRAY_CLOSE = 4
    TOK_KEY = 5
    TOK_STRING = 6
    TOK_NUMBER = 7
    TOK_TRUE = 8
    TOK_FALSE = 9
    TOK_NULL = 10
End Enum

' --- PARALLEL SCALAR VECTOR STORAGE ---
Private TokType() As Byte
Private TokOffset() As Long
Private TokLength() As Long
Private TokNext() As Long
Private TokChild() As Long
Private TokTail() As Long

' --- TRACKING REGISTERS ---
Private TokenCount As Long
Private TokensAllocated As Long

' --- SOURCE BUFFER REGISTERS ---
Private JsonBytes() As Byte
Private JsonByteLength As Long

'property vars
Private m_Strict As Boolean
Private m_CompareMode As Long
Private m_LastErrorContext As String

Private Sub Class_Initialize()
    m_CompareMode = vbTextCompare
    Clear
End Sub

Public Sub Clear()
    TokenCount = 0
    TokensAllocated = 0
    JsonByteLength = 0
    m_LastErrorContext = ""
    Erase TokType
    Erase TokOffset
    Erase TokLength
    Erase TokNext
    Erase TokChild
    Erase TokTail
    Erase JsonBytes
End Sub

Public Sub TrimExcess()
    If TokenCount <= 0 Then
        TokensAllocated = 0
        Erase TokType
        Erase TokOffset
        Erase TokLength
        Erase TokNext
        Erase TokChild
        Erase TokTail
    ElseIf TokensAllocated > TokenCount Then
        TokensAllocated = TokenCount
        ReDim Preserve TokType(TokensAllocated - 1&)
        ReDim Preserve TokOffset(TokensAllocated - 1&)
        ReDim Preserve TokLength(TokensAllocated - 1&)
        ReDim Preserve TokNext(TokensAllocated - 1&)
        ReDim Preserve TokChild(TokensAllocated - 1&)
        ReDim Preserve TokTail(TokensAllocated - 1&)
    End If
End Sub

Private Sub PrepareTokenBuffers(ByVal estTokens As Long)
    Dim cap As Long
    cap = estTokens
    If cap < 64& Then cap = 64&
    If TokensAllocated < cap Then
        TokensAllocated = cap
        ReDim TokType(TokensAllocated - 1&)
        ReDim TokOffset(TokensAllocated - 1&)
        ReDim TokLength(TokensAllocated - 1&)
        ReDim TokNext(TokensAllocated - 1&)
        ReDim TokChild(TokensAllocated - 1&)
        ReDim TokTail(TokensAllocated - 1&)
    End If
End Sub

Private Sub EnsureTokenCapacity()
    If TokenCount >= TokensAllocated Then
        If TokensAllocated <= 0& Then
            TokensAllocated = 64&
        Else
            TokensAllocated = TokensAllocated * 2&
        End If
        ReDim Preserve TokType(TokensAllocated - 1&)
        ReDim Preserve TokOffset(TokensAllocated - 1&)
        ReDim Preserve TokLength(TokensAllocated - 1&)
        ReDim Preserve TokNext(TokensAllocated - 1&)
        ReDim Preserve TokChild(TokensAllocated - 1&)
        ReDim Preserve TokTail(TokensAllocated - 1&)
    End If
End Sub

Public Property Get Count() As Long
    Count = TokenCount
End Property

Public Property Let Strict(ByVal value As Boolean)
    m_Strict = value
End Property

Public Property Get Strict() As Boolean
    Strict = m_Strict
End Property

Public Property Get CompareMode() As Long
    CompareMode = m_CompareMode
End Property

Public Property Let CompareMode(ByVal value As Long)
    If value = vbBinaryCompare Then
        m_CompareMode = vbBinaryCompare
    Else
        m_CompareMode = vbTextCompare
    End If
End Property

Public Property Get LastErrorContext() As String
    LastErrorContext = m_LastErrorContext
End Property

Private Sub ClearEmptyPayload()
    TokenCount = 0
    JsonByteLength = 0
    m_LastErrorContext = ""
    Erase JsonBytes
End Sub

Private Sub RaiseParseError(ByVal errOffset As Long, ByVal bytePos As Long, ByVal msg As String)
    m_LastErrorContext = GetContextChunk(bytePos)
    TokenCount = 0
    JsonByteLength = 0
    Erase JsonBytes
    Err.Raise vbObjectError + errOffset, "JSonFast", "Pos " & CStr(bytePos) & " - " & msg
End Sub

Public Sub Parse(ByRef vntJson As Variant)
    Dim lLen As Long
    Dim lSize As Long

    If VarType(vntJson) = vbString Then
        lLen = Len(vntJson)
        If lLen = 0 Then
            ClearEmptyPayload
            Exit Sub
        End If

        lSize = WideCharToMultiByte(CP_UTF8, 0&, ByVal StrPtr(vntJson), lLen, 0&, 0&, 0&, 0&)
        If lSize <= 0 Then
            ClearEmptyPayload
            Exit Sub
        End If

        ReDim JsonBytes(lSize - 1&) As Byte
        lSize = WideCharToMultiByte(CP_UTF8, 0&, ByVal StrPtr(vntJson), lLen, ByVal VarPtr(JsonBytes(0)), lSize, 0&, 0&)
    ElseIf VarType(vntJson) = (vbByte Or vbArray) Then
        JsonBytes = vntJson
    Else
        ClearEmptyPayload
        Err.Raise vbObjectError + 5001, "JSonFast", "Pos 0 - Invalid data source passed to Parse()"
    End If

    On Error GoTo EmptyArr
    JsonByteLength = UBound(JsonBytes) - LBound(JsonBytes) + 1&
    If LBound(JsonBytes) <> 0 Then
        Dim tmpBytes() As Byte
        ReDim tmpBytes(JsonByteLength - 1&) As Byte
        CopyMemory ByVal VarPtr(tmpBytes(0)), ByVal VarPtr(JsonBytes(LBound(JsonBytes))), JsonByteLength
        JsonBytes = tmpBytes
    End If
    On Error GoTo 0

    If JsonByteLength <= 0 Then
        ClearEmptyPayload
        Exit Sub
    End If

    ParseCurrentBuffer
    Exit Sub

EmptyArr:
    On Error GoTo 0
    ClearEmptyPayload
End Sub

Public Sub ParseBytes(ByRef bytes() As Byte)
    Dim lb As Long
    Dim ub As Long

    On Error GoTo EmptyArr
    lb = LBound(bytes)
    ub = UBound(bytes)
    On Error GoTo 0

    If ub < lb Then
        ClearEmptyPayload
        Exit Sub
    End If

    JsonByteLength = ub - lb + 1&
    ReDim JsonBytes(JsonByteLength - 1&) As Byte
    CopyMemory ByVal VarPtr(JsonBytes(0)), ByVal VarPtr(bytes(lb)), JsonByteLength
    ParseCurrentBuffer
    Exit Sub

EmptyArr:
    On Error GoTo 0
    ClearEmptyPayload
End Sub

Public Sub ParseFile(ByVal sPath As String)
    Dim fNum As Integer
    Dim fLen As Long

    If LenB(sPath) = 0 Then
        ClearEmptyPayload
        Err.Raise vbObjectError + 5001, "JSonFast", "Empty file path passed to ParseFile()"
    End If

    fNum = FreeFile
    Open sPath For Binary Access Read As #fNum
    fLen = LOF(fNum)
    If fLen <= 0 Then
        Close #fNum
        ClearEmptyPayload
        Exit Sub
    End If
    ReDim JsonBytes(fLen - 1&) As Byte
    Get #fNum, , JsonBytes
    Close #fNum

    JsonByteLength = fLen
    ParseCurrentBuffer
End Sub

Private Sub ParseCurrentBuffer()
    Dim lBytePos As Long
    Dim rootByte As Byte

    TokenCount = 0
    m_LastErrorContext = ""

    If JsonByteLength >= 3& Then
        If JsonBytes(0) = 239 And JsonBytes(1) = 187 And JsonBytes(2) = 191 Then
            lBytePos = 3&
        End If
    End If

    SkipWhitespace lBytePos
    If lBytePos >= JsonByteLength Then
        ClearEmptyPayload
        Exit Sub
    End If

    PrepareTokenBuffers JsonByteLength \ 6&

    rootByte = JsonBytes(lBytePos)
    If rootByte = 123 Then
        ParseObject lBytePos, -1&, 1&
    ElseIf rootByte = 91 Then
        ParseArray lBytePos, -1&, 1&
    Else
        RaiseParseError 5002, lBytePos, "JSON payload must start with '{' or '['"
    End If

    If m_Strict Then
        SkipWhitespace lBytePos
        If lBytePos < JsonByteLength Then
            RaiseParseError 5011, lBytePos, "Trailing content after root value"
        End If
    End If

    TrimExcess
End Sub

Private Function ParseObject(ByRef lBytePos As Long, ByVal parentIdx As Long, ByVal depth As Long) As Long
    Dim currentIdx As Long
    Dim lastElementIdx As Long
    Dim sawComma As Boolean
    Dim closeIdx As Long
    Dim keyIdx As Long
    Dim valIdx As Long
    Dim nextByte As Byte

    If depth > MAX_DEPTH Then
        RaiseParseError 5013, lBytePos, "Maximum JSON nesting depth exceeded"
    End If

    EnsureTokenCapacity
    currentIdx = TokenCount
    TokenCount = TokenCount + 1&

    TokType(currentIdx) = TOK_OBJECT_OPEN
    TokOffset(currentIdx) = lBytePos
    TokLength(currentIdx) = 1&
    TokNext(currentIdx) = -1&
    TokChild(currentIdx) = -1&
    TokTail(currentIdx) = -1&

    If parentIdx <> -1& Then
        If TokChild(parentIdx) = -1& Then TokChild(parentIdx) = currentIdx
    End If

    lBytePos = lBytePos + 1&    ' Skip '{'
    lastElementIdx = -1&
    sawComma = False

    Do
        SkipWhitespace lBytePos
        If lBytePos >= JsonByteLength Then
            RaiseParseError 5005, lBytePos, "Unexpected EOF inside object"
        End If

        If JsonBytes(lBytePos) = 125 Then    ' '}'
            If m_Strict And sawComma Then
                RaiseParseError 5005, lBytePos, "Trailing comma in object"
            End If
            lBytePos = lBytePos + 1&
            EnsureTokenCapacity
            closeIdx = TokenCount
            TokenCount = TokenCount + 1&
            TokType(closeIdx) = TOK_OBJECT_CLOSE
            TokOffset(closeIdx) = lBytePos - 1&
            TokLength(closeIdx) = 1&
            TokNext(closeIdx) = -1&
            TokChild(closeIdx) = currentIdx
            TokTail(closeIdx) = -1&
            TokTail(currentIdx) = closeIdx
            ParseObject = currentIdx
            Exit Function
        End If

        sawComma = False
        If JsonBytes(lBytePos) <> 34 Then
            RaiseParseError 5004, lBytePos, "Expected string property key (found ASCII " & CStr(JsonBytes(lBytePos)) & ")"
        End If

        keyIdx = ConsumeString(lBytePos, currentIdx, TOK_KEY)

        If lastElementIdx = -1& Then
            TokChild(currentIdx) = keyIdx
        Else
            TokNext(lastElementIdx) = keyIdx
        End If
        lastElementIdx = keyIdx

        SkipWhitespace lBytePos
        If lBytePos >= JsonByteLength Then
            RaiseParseError 5004, lBytePos, "Unexpected EOF waiting for ':'"
        End If
        If JsonBytes(lBytePos) <> 58 Then
            RaiseParseError 5004, lBytePos, "Expected ':' delimiter"
        End If
        lBytePos = lBytePos + 1&    ' Skip ':'

        valIdx = ParseValue(lBytePos, keyIdx, depth + 1&)
        TokChild(keyIdx) = valIdx

        SkipWhitespace lBytePos
        If lBytePos >= JsonByteLength Then
            RaiseParseError 5005, lBytePos, "Unexpected EOF inside object"
        End If

        nextByte = JsonBytes(lBytePos)
        If nextByte = 44 Then
            lBytePos = lBytePos + 1&
            sawComma = True
        ElseIf nextByte <> 125 Then
            RaiseParseError 5005, lBytePos, "Expected ',' or '}' (found ASCII " & CStr(nextByte) & ")"
        End If
    Loop

    ParseObject = currentIdx
End Function

Private Function ParseArray(ByRef lBytePos As Long, ByVal parentIdx As Long, ByVal depth As Long) As Long
    Dim currentIdx As Long
    Dim lastElementIdx As Long
    Dim sawComma As Boolean
    Dim closeIdx As Long
    Dim valIdx As Long
    Dim nextByte As Byte

    If depth > MAX_DEPTH Then
        RaiseParseError 5013, lBytePos, "Maximum JSON nesting depth exceeded"
    End If

    EnsureTokenCapacity
    currentIdx = TokenCount
    TokenCount = TokenCount + 1&

    TokType(currentIdx) = TOK_ARRAY_OPEN
    TokOffset(currentIdx) = lBytePos
    TokLength(currentIdx) = 1&
    TokNext(currentIdx) = -1&
    TokChild(currentIdx) = -1&
    TokTail(currentIdx) = -1&

    If parentIdx <> -1& Then
        If TokChild(parentIdx) = -1& Then TokChild(parentIdx) = currentIdx
    End If

    lBytePos = lBytePos + 1&    ' Skip '['
    lastElementIdx = -1&
    sawComma = False

    Do
        SkipWhitespace lBytePos
        If lBytePos >= JsonByteLength Then
            RaiseParseError 5006, lBytePos, "Unexpected EOF inside array"
        End If

        If JsonBytes(lBytePos) = 93 Then    ' ']'
            If m_Strict And sawComma Then
                RaiseParseError 5006, lBytePos, "Trailing comma in array"
            End If
            lBytePos = lBytePos + 1&
            EnsureTokenCapacity
            closeIdx = TokenCount
            TokenCount = TokenCount + 1&
            TokType(closeIdx) = TOK_ARRAY_CLOSE
            TokOffset(closeIdx) = lBytePos - 1&
            TokLength(closeIdx) = 1&
            TokNext(closeIdx) = -1&
            TokChild(closeIdx) = currentIdx
            TokTail(closeIdx) = -1&
            TokTail(currentIdx) = closeIdx
            ParseArray = currentIdx
            Exit Function
        End If

        sawComma = False
        valIdx = ParseValue(lBytePos, currentIdx, depth + 1&)

        If lastElementIdx = -1& Then
            TokChild(currentIdx) = valIdx
        Else
            TokNext(lastElementIdx) = valIdx
        End If
        lastElementIdx = valIdx

        SkipWhitespace lBytePos
        If lBytePos >= JsonByteLength Then
            RaiseParseError 5006, lBytePos, "Unexpected EOF inside array"
        End If

        nextByte = JsonBytes(lBytePos)
        If nextByte = 44 Then
            lBytePos = lBytePos + 1&
            sawComma = True
        ElseIf nextByte <> 93 Then
            RaiseParseError 5006, lBytePos, "Expected ',' or ']' (found ASCII " & CStr(nextByte) & ")"
        End If
    Loop

    ParseArray = currentIdx
End Function

Private Function ParseValue(ByRef lBytePos As Long, ByVal parentIdx As Long, ByVal depth As Long) As Long
    SkipWhitespace lBytePos
    If lBytePos >= JsonByteLength Then
        RaiseParseError 5007, lBytePos, "Unexpected EOF waiting for JSON value"
    End If

    Dim targetByte As Byte
    Dim thisValIdx As Long

    targetByte = JsonBytes(lBytePos)
    thisValIdx = TokenCount

    Select Case targetByte
        Case 34:
            thisValIdx = ConsumeString(lBytePos, parentIdx, TOK_STRING)
        Case 123:
            thisValIdx = ParseObject(lBytePos, parentIdx, depth)
        Case 91:
            thisValIdx = ParseArray(lBytePos, parentIdx, depth)
        Case 116:
            thisValIdx = ConsumeLiteral(lBytePos, parentIdx, TOK_TRUE, 4&)
        Case 102:
            thisValIdx = ConsumeLiteral(lBytePos, parentIdx, TOK_FALSE, 5&)
        Case 110:
            thisValIdx = ConsumeLiteral(lBytePos, parentIdx, TOK_NULL, 4&)
        Case 45, 48 To 57:
            thisValIdx = ConsumeNumber(lBytePos, parentIdx)
        Case Else
            RaiseParseError 5007, lBytePos, "Invalid lexical character (ASCII " & CStr(targetByte) & ")"
    End Select

    ParseValue = thisValIdx
End Function





Private Function ConsumeString(ByRef lBytePos As Long, ByVal parentIdx As Long, ByVal tType As Byte) As Long
    Dim lStart As Long
    Dim lEnd As Long
    Dim thisTokenIdx As Long
    Dim lSlashCheck As Long
    Dim lSlashCount As Long

    lBytePos = lBytePos + 1
    lStart = lBytePos

    lEnd = lStart
    Do While lEnd < JsonByteLength
        If JsonBytes(lEnd) = 34 Then
            lSlashCount = 0
            lSlashCheck = lEnd - 1
            Do While lSlashCheck >= lStart
                If JsonBytes(lSlashCheck) = 92 Then
                    lSlashCount = lSlashCount + 1
                    lSlashCheck = lSlashCheck - 1
                Else
                    Exit Do
                End If
            Loop
            If (lSlashCount And 1&) = 0& Then Exit Do
        End If
        lEnd = lEnd + 1
    Loop
    lBytePos = lEnd + 1

    If lBytePos > JsonByteLength Then
        RaiseParseError 5008, lStart - 1&, "Unterminated string sequence in payload"
    End If

    EnsureTokenCapacity
    thisTokenIdx = TokenCount
    TokenCount = TokenCount + 1

    TokType(thisTokenIdx) = tType
    TokOffset(thisTokenIdx) = lStart
    TokLength(thisTokenIdx) = lEnd - lStart
    TokNext(thisTokenIdx) = -1
    TokChild(thisTokenIdx) = -1
    TokTail(thisTokenIdx) = -1

    ConsumeString = thisTokenIdx
End Function

Private Function ConsumeNumber(ByRef lBytePos As Long, ByVal parentIdx As Long) As Long
    Dim lStart As Long
    Dim thisTokenIdx As Long

    lStart = lBytePos
    Do While lBytePos < JsonByteLength
        Select Case JsonBytes(lBytePos)
            Case 48 To 57, 46, 69, 101, 43, 45
                lBytePos = lBytePos + 1
            Case Else
                Exit Do
        End Select
    Loop

    EnsureTokenCapacity
    thisTokenIdx = TokenCount
    TokenCount = TokenCount + 1

    TokType(thisTokenIdx) = TOK_NUMBER
    TokOffset(thisTokenIdx) = lStart
    TokLength(thisTokenIdx) = lBytePos - lStart
    TokNext(thisTokenIdx) = -1
    TokChild(thisTokenIdx) = -1
    TokTail(thisTokenIdx) = -1

    ConsumeNumber = thisTokenIdx
End Function

Private Function ConsumeLiteral(ByRef lBytePos As Long, ByVal parentIdx As Long, ByVal tType As Byte, ByVal lLength As Long) As Long
    Dim thisTokenIdx As Long
    Dim bBadLiteral As Boolean

    EnsureTokenCapacity
    thisTokenIdx = TokenCount
    TokenCount = TokenCount + 1

    TokType(thisTokenIdx) = tType
    TokOffset(thisTokenIdx) = lBytePos
    TokLength(thisTokenIdx) = lLength
    TokNext(thisTokenIdx) = -1
    TokChild(thisTokenIdx) = -1
    TokTail(thisTokenIdx) = -1


    If ((lLength <> 4) And (lLength <> 5)) Or ((lBytePos + lLength) > JsonByteLength) Then
        RaiseParseError 5010, lBytePos, "Unexpected EOF in literal"
    End If

    If m_Strict Then
        Select Case tType
            Case TOK_TRUE
                If JsonBytes(lBytePos) <> 116 Or JsonBytes(lBytePos + 1) <> 114 Or _
                   JsonBytes(lBytePos + 2) <> 117 Or JsonBytes(lBytePos + 3) <> 101 Then
                    bBadLiteral = True
                End If

            Case TOK_FALSE
                If JsonBytes(lBytePos) <> 102 Or JsonBytes(lBytePos + 1) <> 97 Or _
                   JsonBytes(lBytePos + 2) <> 108 Or JsonBytes(lBytePos + 3) <> 115 Or _
                   JsonBytes(lBytePos + 4) <> 101 Then
                    bBadLiteral = True
                End If

            Case TOK_NULL
                If JsonBytes(lBytePos) <> 110 Or JsonBytes(lBytePos + 1) <> 117 Or _
                   JsonBytes(lBytePos + 2) <> 108 Or JsonBytes(lBytePos + 3) <> 108 Then
                    bBadLiteral = True
                End If
        End Select
        If bBadLiteral Then RaiseParseError 5010, lBytePos, "Invalid or malformed literal."
    End If


    lBytePos = lBytePos + lLength
    ConsumeLiteral = thisTokenIdx
End Function


Private Sub SkipWhitespace(ByRef lBytePos As Long)
    Do While lBytePos < JsonByteLength
        Select Case JsonBytes(lBytePos)
            Case 32, 9, 10, 13
                lBytePos = lBytePos + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub


' --- CORE INTERFACE ---
Public Property Get Item(ByVal sPath As String) As String
Attribute Item.VB_UserMemId = 0
    Dim targetIdx As Long

    If TokenCount = 0 Then Exit Property

    ' Normalize path boundaries cleanly
    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    ' Core fix: If requesting a top-level root element value, search right from index 0
    targetIdx = NavigateToPath(0&, sPath)

    If targetIdx <> -1 Then
        Item = ResolveValueString(targetIdx)
    End If
End Property

Public Property Get ItemAsDate(ByVal sPath As String, Optional ByVal AdjustToLocal As Boolean = True) As Date
    Dim targetIdx As Long

    If TokenCount = 0 Then Exit Property

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)

    If targetIdx <> -1 Then
        If TokType(targetIdx) = TOK_STRING And TokLength(targetIdx) >= 10 Then
            ' Explicitly pass our main JsonBytes database register reference down to convert
            ItemAsDate = ParseIsoDateFromBytes(JsonBytes, TokOffset(targetIdx), TokLength(targetIdx))

            If AdjustToLocal Then
                ItemAsDate = UtcToLocalDate(ItemAsDate)
            End If
        End If
    End If
End Property

Public Function ItemAsLong(ByVal sPath As String) As Long
    Dim targetIdx As Long
    Dim sVal As String
    Dim dVal As Double

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)
    If targetIdx = -1 Then Exit Function

    Select Case TokType(targetIdx)
        Case TOK_NUMBER
            sVal = StringFromBytes(TokOffset(targetIdx), TokLength(targetIdx))
            dVal = Val(sVal)
            If dVal >= -2147483648# And dVal <= 2147483647# Then
                ItemAsLong = CLng(dVal)
            Else
                Err.Raise vbObjectError + 5012, "JSonFast", "Value out of Long range at path: " & sPath
            End If
        Case TOK_TRUE
            ItemAsLong = 1
        Case TOK_FALSE, TOK_NULL
            ItemAsLong = 0
    End Select
End Function

Public Function ItemAsDouble(ByVal sPath As String) As Double
    Dim targetIdx As Long
    Dim sVal As String

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)
    If targetIdx = -1 Then Exit Function

    Select Case TokType(targetIdx)
        Case TOK_NUMBER
            sVal = StringFromBytes(TokOffset(targetIdx), TokLength(targetIdx))
            ItemAsDouble = CDbl(Val(sVal))
        Case TOK_TRUE
            ItemAsDouble = 1
        Case TOK_FALSE, TOK_NULL
            ItemAsDouble = 0
    End Select
End Function

Public Function ItemAsBoolean(ByVal sPath As String) As Boolean
    Dim targetIdx As Long
    Dim sVal As String

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)
    If targetIdx = -1 Then Exit Function

    Select Case TokType(targetIdx)
        Case TOK_TRUE
            ItemAsBoolean = True
        Case TOK_FALSE, TOK_NULL
            ItemAsBoolean = False
        Case TOK_NUMBER
            sVal = StringFromBytes(TokOffset(targetIdx), TokLength(targetIdx))
             ItemAsBoolean = (CDbl(Val(sVal)) <> 0#)
        Case TOK_STRING
            sVal = ResolveValueString(targetIdx)
            ItemAsBoolean = (StrComp(sVal, "true", vbTextCompare) = 0)
    End Select
End Function

Public Function GetRaw(ByVal sPath As String) As String
    Dim targetIdx As Long
    Dim closeIdx As Long
    Dim lStart As Long
    Dim lEnd As Long

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)
    If targetIdx = -1 Then Exit Function

    ' for containers use the matching close token so the slice includes the full structure
    If TokType(targetIdx) = TOK_OBJECT_OPEN Or TokType(targetIdx) = TOK_ARRAY_OPEN Then
        closeIdx = TokTail(targetIdx)
        If closeIdx = -1 Then Exit Function
        lStart = TokOffset(targetIdx)
        lEnd = TokOffset(closeIdx) + TokLength(closeIdx)
    Else
        lStart = TokOffset(targetIdx)
        lEnd = lStart + TokLength(targetIdx)
    End If

    If lEnd > lStart And lEnd <= JsonByteLength Then
        GetRaw = StringFromBytes(lStart, lEnd - lStart)
    End If
End Function


Public Function Exists(ByVal sPath As String) As Boolean
    Dim targetIdx As Long

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)
    Exists = (targetIdx <> -1)
End Function

Private Function NormalizePath(ByVal sPath As String) As String
    Dim n As Long
    Dim startPos As Long
    Dim endPos As Long

    n = Len(sPath)
    If n <= 0 Then Exit Function
    startPos = 1
    endPos = n
    If AscW(Mid$(sPath, 1, 1)) = 47 Then startPos = 2
    If endPos >= startPos Then
        If AscW(Mid$(sPath, endPos, 1)) = 47 Then endPos = endPos - 1
    End If
    If startPos > endPos Then
        NormalizePath = ""
    ElseIf startPos = 1 And endPos = n Then
        NormalizePath = sPath
    Else
        NormalizePath = Mid$(sPath, startPos, endPos - startPos + 1)
    End If
End Function

Private Function TryParseArrayIndex(ByVal sSeg As String, ByRef outIdx As Long) As Boolean
    Dim n As Long
    Dim acc As Long
    Dim i As Long
    Dim ch As Long

    n = Len(sSeg)
    If n <= 0 Or n > 9 Then Exit Function
    For i = 1 To n
        ch = AscW(Mid$(sSeg, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
        acc = acc * 10& + (ch - 48&)
    Next i
    outIdx = acc
    TryParseArrayIndex = True
End Function

Private Function BytesContainByte(ByVal off As Long, ByVal length As Long, ByVal target As Byte) As Boolean
    Dim i As Long
    Dim endPos As Long
    endPos = off + length - 1&
    For i = off To endPos
        If JsonBytes(i) = target Then
            BytesContainByte = True
            Exit Function
        End If
    Next i
End Function

Private Sub PrepareSearchKeyUtf8(ByVal sKey As String, ByRef outBytes() As Byte, ByRef outLen As Long, ByRef outIsAscii As Boolean)
    Dim n As Long
    Dim allAscii As Boolean
    Dim i As Long
    Dim ch As Long
    Dim cb As Long

    n = Len(sKey)
    If n <= 0 Then
        Erase outBytes
        outLen = 0
        outIsAscii = True
        Exit Sub
    End If

    allAscii = True
    For i = 1 To n
        ch = AscW(Mid$(sKey, i, 1))
        If ch < 0 Or ch >= 128 Then
            allAscii = False
            Exit For
        End If
    Next i

    If allAscii Then
        ReDim outBytes(n - 1&) As Byte
        For i = 1 To n
            outBytes(i - 1&) = CByte(AscW(Mid$(sKey, i, 1)))
        Next i
        outLen = n
        outIsAscii = True
    Else
        cb = WideCharToMultiByte(CP_UTF8, 0&, ByVal StrPtr(sKey), n, 0&, 0&, 0&, 0&)
        If cb <= 0 Then
            Erase outBytes
            outLen = 0
        Else
            ReDim outBytes(cb - 1&) As Byte
            WideCharToMultiByte CP_UTF8, 0&, ByVal StrPtr(sKey), n, ByVal VarPtr(outBytes(0)), cb, 0&, 0&
            outLen = cb
        End If
        outIsAscii = False
    End If
End Sub

Private Function KeyMatchesTarget(ByVal keyTokIdx As Long, ByVal sTarget As String, ByRef targetUtf8() As Byte, ByVal targetLen As Long, ByVal targetIsAscii As Boolean) As Boolean
    Dim tokOff As Long
    Dim tokLen As Long
    Dim i As Long
    Dim rb As Byte
    Dim tb As Byte

    tokOff = TokOffset(keyTokIdx)
    tokLen = TokLength(keyTokIdx)

    If tokLen <> targetLen Then
        If BytesContainByte(tokOff, tokLen, 92) Then
            KeyMatchesTarget = (StrComp(ResolveValueString(keyTokIdx), sTarget, m_CompareMode) = 0)
        End If
        Exit Function
    End If

    If tokLen = 0 Then
        KeyMatchesTarget = True
        Exit Function
    End If

    If m_CompareMode = vbBinaryCompare Then
        For i = 0 To tokLen - 1&
            rb = JsonBytes(tokOff + i)
            If rb = 92 Then
                KeyMatchesTarget = (StrComp(ResolveValueString(keyTokIdx), sTarget, m_CompareMode) = 0)
                Exit Function
            End If
            If rb <> targetUtf8(i) Then Exit Function
        Next i
        KeyMatchesTarget = True
    Else
        If targetIsAscii Then
            For i = 0 To tokLen - 1&
                rb = JsonBytes(tokOff + i)
                If rb = 92 Then
                    KeyMatchesTarget = (StrComp(ResolveValueString(keyTokIdx), sTarget, m_CompareMode) = 0)
                    Exit Function
                End If
                If rb >= 128 Then Exit Function
                tb = targetUtf8(i)
                If rb <> tb Then
                    If rb >= 97 And rb <= 122 Then rb = rb - 32
                    If tb >= 97 And tb <= 122 Then tb = tb - 32
                    If rb <> tb Then Exit Function
                End If
            Next i
            KeyMatchesTarget = True
        Else
            If BytesContainByte(tokOff, tokLen, 92) Then
                KeyMatchesTarget = (StrComp(ResolveValueString(keyTokIdx), sTarget, m_CompareMode) = 0)
                Exit Function
            End If
            KeyMatchesTarget = (StrComp(StringFromBytes(tokOff, tokLen), sTarget, m_CompareMode) = 0)
        End If
    End If
End Function

Private Function NavigateToPath(ByVal startIdx As Long, ByVal sPath As String) As Long
    Dim segments() As String
    Dim currentIdx As Long
    Dim i As Long
    Dim sTargetSegment As String
    Dim bFound As Boolean
    Dim targetUtf8() As Byte
    Dim targetLen As Long
    Dim targetIsAscii As Boolean
    Dim childIdx As Long
    Dim targetArrIdx As Long
    Dim arrayWalker As Long
    Dim currentArrPos As Long

    NavigateToPath = -1&
    If TokenCount = 0 Then Exit Function
    sPath = NormalizePath(sPath)
    If LenB(sPath) = 0 Then
        NavigateToPath = startIdx
        Exit Function
    End If

    segments = Split(sPath, "/")
    currentIdx = startIdx

    For i = LBound(segments) To UBound(segments)
        If currentIdx < 0 Or currentIdx >= TokenCount Then
            NavigateToPath = -1&
            Exit Function
        End If

        sTargetSegment = segments(i)
        bFound = False

        If TokType(currentIdx) = TOK_KEY Then
            currentIdx = TokChild(currentIdx)
            If currentIdx = -1& Then Exit Function
        End If

        If TokType(currentIdx) = TOK_OBJECT_OPEN Then
            PrepareSearchKeyUtf8 sTargetSegment, targetUtf8, targetLen, targetIsAscii
            childIdx = TokChild(currentIdx)

            Do While childIdx <> -1&
                If TokType(childIdx) = TOK_KEY Then
                    If KeyMatchesTarget(childIdx, sTargetSegment, targetUtf8, targetLen, targetIsAscii) Then
                        currentIdx = childIdx
                        bFound = True
                        Exit Do
                    End If
                End If
                childIdx = TokNext(childIdx)
            Loop

        ElseIf TokType(currentIdx) = TOK_ARRAY_OPEN Then
            If TryParseArrayIndex(sTargetSegment, targetArrIdx) Then
                arrayWalker = TokChild(currentIdx)
                currentArrPos = 0

                Do While arrayWalker <> -1&
                    If currentArrPos = targetArrIdx Then
                        currentIdx = arrayWalker
                        bFound = True
                        Exit Do
                    End If
                    currentArrPos = currentArrPos + 1&
                    arrayWalker = TokNext(arrayWalker)
                Loop
            End If
        End If

        If Not bFound Then
            NavigateToPath = -1&
            Exit Function
        End If
    Next i

    If currentIdx >= 0 And currentIdx < TokenCount Then
        If TokType(currentIdx) = TOK_KEY Then
            NavigateToPath = TokChild(currentIdx)
        Else
            NavigateToPath = currentIdx
        End If
    Else
        NavigateToPath = -1&
    End If
End Function

Public Function GetArrayCount(ByVal sPath As String) As Long
    Dim targetIdx As Long

    If TokenCount = 0 Then Exit Function

    If Left$(sPath, 1) = "/" Then sPath = Mid$(sPath, 2)
    If Right$(sPath, 1) = "/" Then sPath = Left$(sPath, Len(sPath) - 1)

    targetIdx = NavigateToPath(0&, sPath)

    If targetIdx <> -1 Then
        If TokType(targetIdx) = TOK_ARRAY_OPEN Then
            Dim childIdx As Long
            childIdx = TokChild(targetIdx)
            Do While childIdx <> -1
                GetArrayCount = GetArrayCount + 1
                childIdx = TokNext(childIdx)
            Loop
        End If
    End If
End Function


'Low-level token access

Public Function GetTokenType(ByVal Index As Long) As Byte
    If Index < 0 Or Index >= TokenCount Then Exit Function
    GetTokenType = TokType(Index)
End Function

Public Function GetFirstChild(ByVal Index As Long) As Long
    GetFirstChild = -1
    If Index < 0 Or Index >= TokenCount Then Exit Function
    GetFirstChild = TokChild(Index)
End Function

Public Function GetNextSibling(ByVal Index As Long) As Long
    Dim nextIdx As Long
    GetNextSibling = -1
    If Index < 0 Or Index >= TokenCount Then Exit Function
    nextIdx = TokNext(Index)
    If nextIdx <> -1 Then
        If TokType(nextIdx) <> TOK_OBJECT_CLOSE And TokType(nextIdx) <> TOK_ARRAY_CLOSE Then
            GetNextSibling = nextIdx
        End If
    End If
End Function

Public Function GetValueString(ByVal Index As Long) As String
    If Index < 0 Or Index >= TokenCount Then Exit Function
    GetValueString = ResolveValueString(Index)
End Function

' Convenience Walkers
'GetArrayItem walks the sibling chain n steps from TokChild. GetObjectValue walks the keys and does a single ResolveValueString + compare per
'key (same work NavigateToPath already does, but without the path-splitting overhead when the caller already holds the object token).
Public Function GetArrayItem(ByVal arrayIndex As Long, ByVal Index As Long) As Long
    Dim child As Long
    Dim n As Long

    GetArrayItem = -1
    If arrayIndex < 0 Or arrayIndex >= TokenCount Then Exit Function
    If TokType(arrayIndex) <> TOK_ARRAY_OPEN Then Exit Function
    If Index < 0 Then Exit Function

    child = TokChild(arrayIndex)
    n = 0
    Do While child <> -1
        If n = Index Then
            GetArrayItem = child
            Exit Function
        End If
        n = n + 1
        child = TokNext(child)
    Loop
End Function

Public Function GetObjectValue(ByVal objectIndex As Long, ByVal sKey As String) As Long
    Dim child As Long
    Dim targetUtf8() As Byte
    Dim targetLen As Long
    Dim targetIsAscii As Boolean

    GetObjectValue = -1&
    If objectIndex < 0 Or objectIndex >= TokenCount Then Exit Function
    If TokType(objectIndex) <> TOK_OBJECT_OPEN Then Exit Function
    If LenB(sKey) = 0 Then Exit Function

    PrepareSearchKeyUtf8 sKey, targetUtf8, targetLen, targetIsAscii

    child = TokChild(objectIndex)
    Do While child <> -1&
        If TokType(child) = TOK_KEY Then
            If KeyMatchesTarget(child, sKey, targetUtf8, targetLen, targetIsAscii) Then
                GetObjectValue = TokChild(child)
                Exit Function
            End If
        End If
        child = TokNext(child)
    Loop
End Function

'returns the first child index of the array at that path (or -1). Caller then uses GetNextSibling.
Public Function EnumerateArray(ByVal path As String) As Long
    Dim idx As Long

    EnumerateArray = -1
    If TokenCount = 0 Then Exit Function

    If Left$(path, 1) = "/" Then path = Mid$(path, 2)
    If Right$(path, 1) = "/" Then path = Left$(path, Len(path) - 1)

    idx = NavigateToPath(0&, path)
    If idx = -1 Then Exit Function
    If TokType(idx) <> TOK_ARRAY_OPEN Then Exit Function

    EnumerateArray = TokChild(idx)
End Function

Public Function EnumerateObject(ByVal path As String) As Long
    Dim idx As Long

    EnumerateObject = -1
    If TokenCount = 0 Then Exit Function

    If Left$(path, 1) = "/" Then path = Mid$(path, 2)
    If Right$(path, 1) = "/" Then path = Left$(path, Len(path) - 1)

    idx = NavigateToPath(0&, path)
    If idx = -1 Then Exit Function
    If TokType(idx) <> TOK_OBJECT_OPEN Then Exit Function

    EnumerateObject = TokChild(idx)
End Function


Private Function ResolveValueString(ByVal tokenIdx As Long) As String
    Dim lOffset As Long
    Dim lLength As Long
    Dim tType As Byte

    tType = TokType(tokenIdx)
    lOffset = TokOffset(tokenIdx)
    lLength = TokLength(tokenIdx)

    Select Case tType
        Case TOK_KEY, TOK_STRING, TOK_NUMBER
            If lLength > 0 Then
                ' Extract the raw string from bytes first
                Dim sRawValue As String
                sRawValue = StringFromBytes(lOffset, lLength)

                ' AUTOMATIC UNESCAPING PASS:
                ' Check if this specific string literal contains a backslash escape marker.
                ' If it does, run it through UnEscape
                If tType = TOK_STRING Or tType = TOK_KEY Then
                    If InStr(sRawValue, "\") > 0 Then
                        ResolveValueString = UnEscape(sRawValue)
                        Exit Function
                    End If
                End If

                ' value path: Return the raw decoded text
                ResolveValueString = sRawValue
            Else
                ResolveValueString = ""
            End If
        Case TOK_TRUE
            ResolveValueString = "true"
        Case TOK_FALSE
            ResolveValueString = "false"
        Case TOK_NULL
            ResolveValueString = "null"
    End Select
End Function


Private Function StringFromBytes(ByVal lOffset As Long, ByVal lLength As Long) As String
    Dim lSize As Long
    If lLength <= 0 Or lOffset < 0 Or (lOffset + lLength) > JsonByteLength Then Exit Function
    lSize = MultiByteToWideChar(CP_UTF8, 0&, ByVal VarPtr(JsonBytes(lOffset)), lLength, 0&, 0&)
    If lSize > 0 Then
        StringFromBytes = String$(lSize, 0)
        Call MultiByteToWideChar(CP_UTF8, 0&, ByVal VarPtr(JsonBytes(lOffset)), lLength, ByVal StrPtr(StringFromBytes), lSize)
    End If
End Function

Private Sub Class_Terminate()
    Clear
End Sub


Public Function GetContextChunk(ByVal CurrentPos As Long) As String
    Dim lStart As Long
    Dim lEnd As Long
    Dim lLength As Long
    Dim lSize As Long

    If CurrentPos > 150 Then
        lStart = CurrentPos - 150
    Else
        lStart = 0
    End If

    If CurrentPos + 150 < JsonByteLength Then
        lEnd = CurrentPos + 150
    Else
        lEnd = JsonByteLength - 1
    End If

    lLength = lEnd - lStart + 1
    If lLength <= 0 Then Exit Function

    ' convert bytes
    lSize = MultiByteToWideChar(CP_UTF8, 0&, ByVal VarPtr(JsonBytes(lStart)), lLength, 0&, 0&)
    If lSize > 0 Then
        GetContextChunk = String$(lSize, 0)
        lSize = MultiByteToWideChar(CP_UTF8, 0&, ByVal VarPtr(JsonBytes(lStart)), lLength, ByVal StrPtr(GetContextChunk), lSize)

        'leave a visual marker indicating exactly where the pointer was sitting
        Dim lMarkerPos As Long
        lMarkerPos = (CurrentPos - lStart) + 1
        If lMarkerPos <= Len(GetContextChunk) Then
            GetContextChunk = Left$(GetContextChunk, lMarkerPos - 1) & "??" & Mid$(GetContextChunk, lMarkerPos)
        End If
    End If
End Function



' =======================================================================================
' JSON FORMATTING AND TRANSFORMATION UTILITIES
' =======================================================================================

Public Function Escape(ByVal strInput As String) As String
    Dim lInputLen As Long
    Dim inArr() As Integer
    Dim outArr() As Integer
    Dim lSrcIdx As Long, lDstIdx As Long, lMaxOutLen As Long
    Dim charCode As Long, nextCharCode As Long
    Dim sHex As String, i As Long
    
    If LenB(strInput) = 0 Then Exit Function

    lInputLen = Len(strInput)

    ' map the string to a 2-byte integer array
    ReDim inArr(lInputLen - 1)
    CopyMemory ByVal VarPtr(inArr(0)), ByVal StrPtr(strInput), lInputLen * 2&

    ' pre-allocate a cushion buffer (Max 6x expansion for \uXXXX states)
    lMaxOutLen = lInputLen * 6&
    ReDim outArr(lMaxOutLen - 1)

    lDstIdx = 0
    For lSrcIdx = 0 To lInputLen - 1
        'signed-to-unsigned conversion for high-order plane characters
        charCode = inArr(lSrcIdx)
        If charCode < 0 Then charCode = charCode + 65536

        ' handle UTF-16 Surrogate Pairs (e.g emojis)
        If charCode >= &HD800 And charCode <= &HDBFF And lSrcIdx < lInputLen - 1 Then
            nextCharCode = inArr(lSrcIdx + 1)
            If nextCharCode < 0 Then nextCharCode = nextCharCode + 65536
            If nextCharCode >= &HDC00 And nextCharCode <= &HDFFF Then
                outArr(lDstIdx) = inArr(lSrcIdx)
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = inArr(lSrcIdx + 1)
                lDstIdx = lDstIdx + 1
                lSrcIdx = lSrcIdx + 1
                GoTo NextChar
            End If
        End If

        ' process Standard Escaping Rules
        Select Case charCode
            Case 34    ' \"
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 34
                lDstIdx = lDstIdx + 1
                
            Case 92    ' \\
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                
            Case 47    ' \/
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 47
                lDstIdx = lDstIdx + 1
                
            Case 8    ' \b
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 98
                lDstIdx = lDstIdx + 1
                
            Case 12    ' \f
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 102
                lDstIdx = lDstIdx + 1
                
            Case 10    ' \n
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 110
                lDstIdx = lDstIdx + 1
                
            Case 13    ' \r
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 114
                lDstIdx = lDstIdx + 1
                
            Case 9    ' \t
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 116
                lDstIdx = lDstIdx + 1
                
            Case 0 To 31, 127 To 159, &HD800 To &HDFFF    ' control characters -> \uXXXX
                outArr(lDstIdx) = 92
                lDstIdx = lDstIdx + 1
                outArr(lDstIdx) = 117
                lDstIdx = lDstIdx + 1
                sHex = Right$("0000" & Hex$(charCode), 4)
                
                For i = 1 To 4
                    outArr(lDstIdx) = AscW(Mid$(sHex, i, 1))
                    lDstIdx = lDstIdx + 1
                Next i
                
            Case Else
                outArr(lDstIdx) = inArr(lSrcIdx)
                lDstIdx = lDstIdx + 1
                
        End Select
NextChar:
    Next lSrcIdx

    ' truncate and compile array back into a BSTR
    If lDstIdx > 0 Then
        Escape = Space$(lDstIdx)
        CopyMemory ByVal StrPtr(Escape), ByVal VarPtr(outArr(0)), lDstIdx * 2&
    End If
End Function

Public Function Minify(ByVal strInput As String) As String
    Dim lInputLen As Long
    Dim inArr() As Integer
    Dim outArr() As Integer
    Dim lSrcIdx As Long, lDstIdx As Long
    Dim bInString As Boolean, bEscape As Boolean
    Dim charCode As Integer

    If LenB(strInput) = 0 Then Exit Function

    lInputLen = Len(strInput)

    ReDim inArr(lInputLen - 1)
    CopyMemory ByVal VarPtr(inArr(0)), ByVal StrPtr(strInput), lInputLen * 2&
    ReDim outArr(lInputLen - 1)

    lDstIdx = 0
    bInString = False
    bEscape = False

    For lSrcIdx = 0 To lInputLen - 1
        charCode = inArr(lSrcIdx)

        If bInString Then
            ' inside a string: copy everything exactly as is
            outArr(lDstIdx) = charCode
            lDstIdx = lDstIdx + 1

            If bEscape Then
                bEscape = False
            ElseIf charCode = 92 Then    ' backslash (\) escape marker
                bEscape = True
            ElseIf charCode = 34 Then    ' closing quote (") found
                bInString = False
            End If
        Else
            ' outside a string: filter out all whitespace
            Select Case charCode
                Case 34    ' opening quote (")
                    bInString = True
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1
                Case 32, 13, 10, 9    ' strip spaces, CR, LF, Tabs, and control characters
                    ' skip
                Case Else
                    'keep characters, numbers, and keys
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1
            End Select
        End If
    Next lSrcIdx

    If lDstIdx > 0 Then
        Minify = Space$(lDstIdx)
        CopyMemory ByVal StrPtr(Minify), ByVal VarPtr(outArr(0)), lDstIdx * 2&
    End If
End Function


Public Function UnEscape(ByVal strInput As String) As String
    Dim lInputLen As Long
    Dim inArr() As Integer
    Dim outArr() As Integer
    Dim lSrcIdx As Long, lDstIdx As Long
    Dim charCode As Long, hexVal As Long, i As Long
    Dim hByte As Integer

    If LenB(strInput) = 0 Then Exit Function

    lInputLen = Len(strInput)

    ReDim inArr(lInputLen - 1)
    CopyMemory ByVal VarPtr(inArr(0)), ByVal StrPtr(strInput), lInputLen * 2&
    ReDim outArr(lInputLen - 1)

    Do While lSrcIdx < lInputLen
        charCode = inArr(lSrcIdx)

        If charCode = 92 And lSrcIdx < lInputLen - 1 Then    ' backslash escape (\)
            lSrcIdx = lSrcIdx + 1
            Select Case inArr(lSrcIdx)
                Case 34  ' \"
                    outArr(lDstIdx) = 34
                    lDstIdx = lDstIdx + 1

                Case 92  ' \\
                    outArr(lDstIdx) = 92
                    lDstIdx = lDstIdx + 1

                Case 47  ' \/
                    outArr(lDstIdx) = 47
                    lDstIdx = lDstIdx + 1

                Case 98   ' \b
                    outArr(lDstIdx) = 8
                    lDstIdx = lDstIdx + 1

                Case 102  ' \f
                    outArr(lDstIdx) = 12
                    lDstIdx = lDstIdx + 1

                Case 110    ' \n
                    outArr(lDstIdx) = 10
                    lDstIdx = lDstIdx + 1

                Case 114  ' \r
                    outArr(lDstIdx) = 13
                    lDstIdx = lDstIdx + 1

                Case 116   ' \t
                    outArr(lDstIdx) = 9
                    lDstIdx = lDstIdx + 1

                Case 117    ' \uXXXX hex evaluation
                    ' make sure 4 hex digits exist
                    If lSrcIdx + 4 < lInputLen Then
                        hexVal = 0
                        For i = 1 To 4
                            lSrcIdx = lSrcIdx + 1
                            hByte = inArr(lSrcIdx)
                            Select Case hByte
                                Case 48 To 57    ' 0-9
                                    hexVal = hexVal * 16& + (hByte - 48)
                                Case 65 To 70   ' A-F
                                    hexVal = hexVal * 16& + (hByte - 55)
                                Case 97 To 102     ' a-f
                                    hexVal = hexVal * 16& + (hByte - 87)
                            End Select
                        Next i

                        If hexVal > 32767 Then hexVal = hexVal - 65536
                        outArr(lDstIdx) = CInt(hexVal)
                        lDstIdx = lDstIdx + 1
                    Else
                        ' out of bounds fallback, write literal markers
                        outArr(lDstIdx) = 92
                        lDstIdx = lDstIdx + 1
                        outArr(lDstIdx) = 117
                        lDstIdx = lDstIdx + 1
                    End If
                Case Else
                    outArr(lDstIdx) = 92
                    lDstIdx = lDstIdx + 1
                    outArr(lDstIdx) = inArr(lSrcIdx)
                    lDstIdx = lDstIdx + 1
            End Select
        Else
            outArr(lDstIdx) = inArr(lSrcIdx)
            lDstIdx = lDstIdx + 1
        End If
        lSrcIdx = lSrcIdx + 1
    Loop

    If lDstIdx > 0 Then
        UnEscape = Space$(lDstIdx)
        CopyMemory ByVal StrPtr(UnEscape), ByVal VarPtr(outArr(0)), lDstIdx * 2&
    End If
End Function

Public Function PrettyPrint(ByVal sInput As String, Optional ByVal indentSpaces As Long = 2) As String

    Dim inArr() As Integer, outArr() As Integer
    Dim lSrcIdx As Long, lDstIdx As Long, lMaxOutLen As Long
    Dim lIndentLevel As Long, lInputLen As Long
    Dim bInString As Boolean, bEscape As Boolean, bEmptyPair As Boolean
    Dim charCode As Integer, NextChar As Integer
    Dim k As Long
    Dim targetClose As Integer
    Dim lLookIdx As Long

    If LenB(sInput) = 0 Then Exit Function
    If indentSpaces < 1 Then indentSpaces = 1

    lInputLen = Len(sInput)

    ReDim inArr(lInputLen - 1)
    CopyMemory ByVal VarPtr(inArr(0)), ByVal StrPtr(sInput), lInputLen * 2&

    lMaxOutLen = lInputLen * (2& + indentSpaces)
    ReDim outArr(lMaxOutLen - 1)

    For lSrcIdx = 0 To lInputLen - 1
        charCode = inArr(lSrcIdx)

        If lDstIdx >= lMaxOutLen - (lIndentLevel * indentSpaces + 10&) Then
            lMaxOutLen = lMaxOutLen + lInputLen + (lIndentLevel * indentSpaces + 16&)
            ReDim Preserve outArr(lMaxOutLen - 1)
        End If

        If bInString Then
            outArr(lDstIdx) = charCode
            lDstIdx = lDstIdx + 1
            If bEscape Then
                bEscape = False
            ElseIf charCode = 92 Then
                bEscape = True
            ElseIf charCode = 34 Then
                bInString = False
            End If
        Else
            Select Case charCode
                Case 34
                    bInString = True
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1

                Case 123, 91
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1

                    bEmptyPair = False
                    If lSrcIdx < lInputLen - 1 Then
                        If charCode = 123 Then
                            targetClose = 125
                        Else
                            targetClose = 93
                        End If

                        lLookIdx = lSrcIdx + 1

                        Do While lLookIdx < lInputLen
                            NextChar = inArr(lLookIdx)
                            If NextChar = 32 Or NextChar = 13 Or NextChar = 10 Or NextChar = 9 Then
                                lLookIdx = lLookIdx + 1
                            Else
                                If NextChar = targetClose Then
                                    bEmptyPair = True
                                    lSrcIdx = lLookIdx - 1
                                End If
                                Exit Do
                            End If
                        Loop
                    End If

                    If Not bEmptyPair Then
                        lIndentLevel = lIndentLevel + 1
                        outArr(lDstIdx) = 13
                        lDstIdx = lDstIdx + 1
                        outArr(lDstIdx) = 10
                        lDstIdx = lDstIdx + 1

                        For k = 1 To lIndentLevel * indentSpaces
                            outArr(lDstIdx) = 32: lDstIdx = lDstIdx + 1
                        Next k
                    End If

                Case 125, 93
                    If lIndentLevel > 0 Then lIndentLevel = lIndentLevel - 1
                    outArr(lDstIdx) = 13
                    lDstIdx = lDstIdx + 1
                    outArr(lDstIdx) = 10
                    lDstIdx = lDstIdx + 1

                    For k = 1 To lIndentLevel * indentSpaces
                        outArr(lDstIdx) = 32: lDstIdx = lDstIdx + 1
                    Next k

                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1

                Case 44
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1
                    outArr(lDstIdx) = 13
                    lDstIdx = lDstIdx + 1
                    outArr(lDstIdx) = 10
                    lDstIdx = lDstIdx + 1

                    For k = 1 To lIndentLevel * indentSpaces
                        outArr(lDstIdx) = 32: lDstIdx = lDstIdx + 1
                    Next k

                Case 58
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1
                    outArr(lDstIdx) = 32
                    lDstIdx = lDstIdx + 1

                Case 32, 13, 10, 9
                    ' skip  whitespace

                Case Else
                    outArr(lDstIdx) = charCode
                    lDstIdx = lDstIdx + 1
            End Select
        End If
    Next lSrcIdx

    If lDstIdx > 0 Then
        PrettyPrint = Space$(lDstIdx)
        CopyMemory ByVal StrPtr(PrettyPrint), ByVal VarPtr(outArr(0)), lDstIdx * 2&
    End If
End Function



' parses an ISO 8601 date string from JsonBytes()
Private Function ParseIsoDateFromBytes(RefBytes() As Byte, ByVal lOffset As Long, ByVal lLength As Long) As Date
    Dim lngYear As Long, lngMonth As Long, lngDay As Long
    Dim lngHour As Long, lngMinute As Long, lngSecond As Long
    Dim lngMilli As Long, lngOffsetMinutes As Long
    Dim lIdx As Long
    Dim b As Byte
    Dim lMilliStart As Long
    Dim sMilliBuf As String
    Dim oHr As Long, oMin As Long

    On Error GoTo ErrorHandling

    ' ASCII digit conversion: (Character - 48)
    ' Format: YYYY-MM-DD
    lngYear = (RefBytes(lOffset) - 48&) * 1000& + (RefBytes(lOffset + 1) - 48&) * 100& + (RefBytes(lOffset + 2) - 48&) * 10& + (RefBytes(lOffset + 3) - 48&)
    lngMonth = (RefBytes(lOffset + 5) - 48&) * 10& + (RefBytes(lOffset + 6) - 48&)
    lngDay = (RefBytes(lOffset + 8) - 48&) * 10& + (RefBytes(lOffset + 9) - 48&)

    ' time sections
    If lLength >= 16 Then
        If RefBytes(lOffset + 10) = 84 Then    ' 'T'
            lngHour = (RefBytes(lOffset + 11) - 48&) * 10& + (RefBytes(lOffset + 12) - 48&)
            lngMinute = (RefBytes(lOffset + 14) - 48&) * 10& + (RefBytes(lOffset + 15) - 48&)

            If lLength >= 19 Then
                If RefBytes(lOffset + 16) = 58 Then    ' ':'
                    lngSecond = (RefBytes(lOffset + 17) - 48&) * 10& + (RefBytes(lOffset + 18) - 48&)
                End If
            End If
        End If
    End If

    ' scan trailing character offsets for milliseconds or custom timezone offsets
    lIdx = 19
    Do While lIdx < lLength
        b = RefBytes(lOffset + lIdx)

        If b = 46 Then    ' '.' found decimal point for milliseconds
            lIdx = lIdx + 1
            sMilliBuf = ""

            ' extract up to 3 decimal digits (ex: .27, .3, or .355 layout)
            Do While lIdx < lLength
                b = RefBytes(lOffset + lIdx)
                If b >= 48 And b <= 57 Then
                    sMilliBuf = sMilliBuf & Chr$(b)
                    lIdx = lIdx + 1
                Else
                    Exit Do
                End If
            Loop

            If Len(sMilliBuf) > 0 Then
                ' normalize variable width up to standard millisecond scale
                lngMilli = CLng(Left$(sMilliBuf & "000", 3))
            End If
            lIdx = lIdx - 1    ' Re-align pointer increment

        ElseIf b = 43 Or b = 45 Then    ' '+' or '-' Zone Offset
            If lIdx + 5 < lLength Then
                oHr = (RefBytes(lOffset + lIdx + 1) - 48&) * 10& + (RefBytes(lOffset + lIdx + 2) - 48&)
                oMin = (RefBytes(lOffset + lIdx + 4) - 48&) * 10& + (RefBytes(lOffset + lIdx + 5) - 48&)
                lngOffsetMinutes = oMin + (oHr * 60&)
                If b = 43 Then lngOffsetMinutes = -lngOffsetMinutes    ' invert to establish UTC baseline
                Exit Do
            End If
        End If
        lIdx = lIdx + 1
    Loop

    ' convert into a vb Date
    ParseIsoDateFromBytes = DateSerial(lngYear, lngMonth, lngDay) + TimeSerial(lngHour, lngMinute, lngSecond)
    If lngMilli > 0 Then ParseIsoDateFromBytes = ParseIsoDateFromBytes + (lngMilli / 86400000#)

    If lngOffsetMinutes <> 0 Then
        ParseIsoDateFromBytes = DateAdd("n", lngOffsetMinutes, ParseIsoDateFromBytes)
    End If

    Exit Function
ErrorHandling:
    ParseIsoDateFromBytes = 0
End Function


'' convert an iso 8601 string to a local date
Public Function IsoToLocalDate(ByVal strIsoDate As String) As Date
    Dim lLen As Long
    Dim tempBytes() As Byte
    Dim dtUtc As Date
    
    lLen = Len(strIsoDate)
    If lLen = 0 Then Exit Function

    tempBytes = StrConv(strIsoDate, vbFromUnicode)

    dtUtc = ParseIsoDateFromBytes(tempBytes, 0&, UBound(tempBytes) + 1)
    IsoToLocalDate = UtcToLocalDate(dtUtc)
End Function

'convert a utc date to local time using the current time zone
Public Function UtcToLocalDate(ByVal dtUtcDate As Date) As Date
    Dim tzi As TIME_ZONE_INFORMATION
    Dim lngBias As Long
    Dim lngResult As Long

    If dtUtcDate = 0 Then Exit Function

    lngResult = GetTimeZoneInformation(tzi)
    If lngResult <> 0 Then
        lngBias = tzi.Bias
        If lngResult = 2 Then lngBias = lngBias + tzi.DaylightBias
        UtcToLocalDate = DateAdd("n", -lngBias, dtUtcDate)
    Else
        UtcToLocalDate = dtUtcDate
    End If
End Function
