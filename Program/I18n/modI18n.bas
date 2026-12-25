Attribute VB_Name = "modI18n"
Option Explicit
'==============================================================================
' modI18n  -  Language engine for AlignmentTools (VBA / AutoCAD)
'
'   Public API
'     AL_T(key)                   UI text in the current language
'     AL_TO(key)                  OUTPUT text (written into drawings). Follows the
'                                 UI language unless "OutputLanguage" is pinned.
'     AL_Localize(text)           Map a list-item text from ANY language to the
'                                 current language (used for saved combo values)
'     AL_ApplyForm(frm)           Apply Caption / ControlTipText / list headings
'                                 of a UserForm from the language file
'     AL_IsKeywordError()         Language independent test for AutoCAD's
'                                 "User input is a keyword" error
'     AL_SetLanguage(code)        Switch language (persisted in the registry)
'     AL_PickLanguage             Command: choose the language from the
'                                 languages found in the Lang folder
'
'   Language files:  <Program>\Lang\<code>.lng   (UTF-8, "key=value")
'   Setting store :  HKCU\Software\VB and VBA Program Settings\
'                    AlignmentTools\AppData\Language   (same place LISP uses)
'
'   This module contains NO non-ASCII characters on purpose, so the project
'   works on any Windows code page.
'==============================================================================

Private Const APP_NAME As String = "AlignmentTools"
Private Const SEC_APP As String = "AppData"
Private Const DEFAULT_LANG As String = "en"
Private Const FALLBACK_LANG As String = "en"

Private m_Lang As String                 ' current UI language code
Private m_OutLang As String              ' output language code ("" = follow UI)
Private m_Cur As Object                  ' Scripting.Dictionary  key -> text (UI language)
Private m_Out As Object                  ' Scripting.Dictionary  (output language)
Private m_En As Object                   ' English fallback
Private m_All As Object                  ' code -> Dictionary, every language (lazy, for AL_Localize)
Private m_LastCheck As Double
Private m_KwTexts As Object              ' known "keyword" error messages

Public AL_DumpMode As Boolean            ' True while DumpFormCaptions runs (no translation)

'------------------------------------------------------------------------------
' Paths
'------------------------------------------------------------------------------
Public Function AL_LangDir() As String
    Dim p As String, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    ' 1) registry Path (same convention as the rest of AlignmentTools)
    p = AL_Root() & "\Program\Lang\"
    If fso.FolderExists(p) Then AL_LangDir = p: Exit Function
    ' 2) relative to the DVB:  ...\Program\AutoCAD 20xx\x.DVB  ->  ...\Program\Lang
    On Error Resume Next
    p = fso.GetParentFolderName(fso.GetParentFolderName(ThisDrawing.Application.VBE.ActiveVBProject.FileName)) & "\Lang\"
    On Error GoTo 0
    If fso.FolderExists(p) Then AL_LangDir = p: Exit Function
    ' 3) next to the drawing-independent default
    AL_LangDir = AL_Root() & "\Program\Lang\"
End Function

'------------------------------------------------------------------------------
' Current language
'------------------------------------------------------------------------------
Public Function AL_CurrentLanguage() As String
    AL_Sync
    AL_CurrentLanguage = m_Lang
End Function

Public Function AL_OutputLanguage() As String
    AL_Sync
    If Len(m_OutLang) > 0 Then AL_OutputLanguage = m_OutLang Else AL_OutputLanguage = m_Lang
End Function

' Re-read the registry at most every 2 seconds, reload tables on change
Private Sub AL_Sync()
    Dim tm As Double, want As String, wantOut As String
    tm = Timer
    If Not m_Cur Is Nothing Then
        If Abs(tm - m_LastCheck) < 2 Then Exit Sub
    End If
    m_LastCheck = tm
    want = Trim$(GetSetting(APP_NAME, SEC_APP, "Language", DEFAULT_LANG))
    If Len(want) = 0 Then want = DEFAULT_LANG
    wantOut = Trim$(GetSetting(APP_NAME, SEC_APP, "OutputLanguage", ""))
    If m_Cur Is Nothing Or want <> m_Lang Or wantOut <> m_OutLang Then
        m_Lang = want
        m_OutLang = wantOut
        Set m_Cur = AL_LoadFile(m_Lang)
        If Len(m_OutLang) > 0 And m_OutLang <> m_Lang Then
            Set m_Out = AL_LoadFile(m_OutLang)
        Else
            Set m_Out = m_Cur
        End If
        If m_En Is Nothing Then Set m_En = AL_LoadFile(FALLBACK_LANG)
    End If
End Sub

Public Sub AL_SetLanguage(ByVal code As String)
    SaveSetting APP_NAME, SEC_APP, "Language", code
    m_LastCheck = 0
    AL_Sync
End Sub

Public Sub AL_SetOutputLanguage(ByVal code As String)
    SaveSetting APP_NAME, SEC_APP, "OutputLanguage", code
    m_LastCheck = 0
    AL_Sync
End Sub

'------------------------------------------------------------------------------
' Lookup
'------------------------------------------------------------------------------
Public Function AL_T(ByVal key As String) As String
    AL_Sync
    AL_T = AL_Get(m_Cur, key)
End Function

Public Function AL_TO(ByVal key As String) As String
    AL_Sync
    AL_TO = AL_Get(m_Out, key)
End Function

Private Function AL_Get(d As Object, ByVal key As String) As String
    If d.Exists(key) Then
        AL_Get = d(key)
    ElseIf Not m_En Is Nothing Then
        If m_En.Exists(key) Then AL_Get = m_En(key) Else AL_Get = "[" & key & "]"
    Else
        AL_Get = "[" & key & "]"
    End If
End Function

Public Function AL_Has(ByVal key As String) As Boolean
    AL_Sync
    AL_Has = m_Cur.Exists(key)
End Function

' Format helper:  AL_TF("key", a, b)  replaces {0}, {1} ...
Public Function AL_TF(ByVal key As String, ParamArray args() As Variant) As String
    Dim s As String, i As Long
    s = AL_T(key)
    For i = LBound(args) To UBound(args)
        s = Replace(s, "{" & (i - LBound(args)) & "}", CStr(args(i)))
    Next i
    AL_TF = s
End Function

'------------------------------------------------------------------------------
' Saved list values:  a value saved in language A is shown in language B
'------------------------------------------------------------------------------
Public Function AL_Localize(ByVal txt As String) As String
    Dim code As Variant, d As Object, k As Variant
    AL_Localize = txt
    If Len(txt) = 0 Then Exit Function
    AL_Sync
    If m_All Is Nothing Then AL_LoadAll
    For Each code In m_All.Keys
        Set d = m_All(code)
        For Each k In d.Keys
            If Left$(k, 4) = "lst." Then
                If d(k) = txt Then
                    If m_Cur.Exists(k) Then AL_Localize = m_Cur(k)
                    Exit Function
                End If
            End If
        Next k
    Next code
End Function

Private Sub AL_LoadAll()
    Dim f As Object, code As String
    Set m_All = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each f In CreateObject("Scripting.FileSystemObject").GetFolder(AL_LangDir()).Files
        If LCase$(Right$(f.Name, 4)) = ".lng" Then
            code = Left$(f.Name, Len(f.Name) - 4)
            If Left$(code, 1) <> "_" Then m_All.Add code, AL_LoadFile(code)
        End If
    Next f
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' File loading (UTF-8, key=value; escapes \n \t \\ \s)
'------------------------------------------------------------------------------
Private Function AL_LoadFile(ByVal code As String) As Object
    Dim d As Object, st As Object, txt As String, lines() As String
    Dim i As Long, ln As String, p As Long, k As String, v As String, fn As String
    Set d = CreateObject("Scripting.Dictionary")
    fn = AL_LangDir() & code & ".lng"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(fn) Then Set AL_LoadFile = d: Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile fn
    txt = st.ReadText
    st.Close
    txt = Replace(txt, vbCrLf, vbLf)
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = lines(i)
        If i = LBound(lines) Then If AscW(Left$(ln, 1)) = &HFEFF Then ln = Mid$(ln, 2)   ' BOM
        If Len(ln) > 0 Then
            If Left$(ln, 1) <> ";" And Left$(ln, 1) <> "#" And Left$(ln, 1) <> "[" Then
                p = InStr(ln, "=")
                If p > 1 Then
                    k = Trim$(Left$(ln, p - 1))
                    v = AL_Unescape(Mid$(ln, p + 1))
                    d(k) = v
                End If
            End If
        End If
    Next i
    Set AL_LoadFile = d
End Function

Private Function AL_Unescape(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" And i < Len(s) Then
            i = i + 1
            Select Case Mid$(s, i, 1)
                Case "n": r = r & vbLf
                Case "t": r = r & vbTab
                Case "s": r = r & " "
                Case "\": r = r & "\"
                Case Else: r = r & "\" & Mid$(s, i, 1)
            End Select
        Else
            r = r & c
        End If
        i = i + 1
    Loop
    AL_Unescape = r
End Function

Public Function AL_Escape(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbTab, "\t")
    If Left$(s, 1) = " " Then s = "\s" & Mid$(s, 2)
    If Right$(s, 1) = " " Then s = Left$(s, Len(s) - 1) & "\s"
    AL_Escape = s
End Function

'------------------------------------------------------------------------------
' UserForm support
'   keys:  frm.<FormName>.Caption
'          frm.<FormName>.<ControlName>.Caption | .ControlTipText
'          frm.<FormName>.<MultiPage>.page<N>.Caption
'          frm.<FormName>.<TabStrip>.tab<N>.Caption
'------------------------------------------------------------------------------
Public Sub AL_ApplyForm(frm As Object)
    If AL_DumpMode Then Exit Sub
    Dim fn As String, ctl As Object, k As String, i As Long
    AL_Sync
    fn = "frm." & frm.Name & "."
    On Error Resume Next
    If m_Cur.Exists(fn & "Caption") Then frm.Caption = m_Cur(fn & "Caption")
    For Each ctl In frm.Controls
        k = fn & ctl.Name & "."
        Select Case TypeName(ctl)
            Case "MultiPage"
                For i = 0 To ctl.Pages.Count - 1
                    If m_Cur.Exists(k & "page" & i & ".Caption") Then ctl.Pages(i).Caption = m_Cur(k & "page" & i & ".Caption")
                Next i
            Case "TabStrip"
                For i = 0 To ctl.Tabs.Count - 1
                    If m_Cur.Exists(k & "tab" & i & ".Caption") Then ctl.Tabs(i).Caption = m_Cur(k & "tab" & i & ".Caption")
                Next i
            Case "Label", "CommandButton", "CheckBox", "OptionButton", "ToggleButton", "Frame"
                If m_Cur.Exists(k & "Caption") Then ctl.Caption = m_Cur(k & "Caption")
        End Select
        If m_Cur.Exists(k & "ControlTipText") Then ctl.ControlTipText = m_Cur(k & "ControlTipText")
    Next ctl
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' AutoCAD "User input is a keyword" - works whatever language AutoCAD runs in
'------------------------------------------------------------------------------
Public Function AL_IsKeywordError() As Boolean
    Dim d As String, parts() As String, i As Long, one As String
    d = Err.Description
    If Len(d) = 0 Then Exit Function
    If m_KwTexts Is Nothing Then
        Set m_KwTexts = CreateObject("Scripting.Dictionary")
        m_KwTexts.CompareMode = 1
        m_KwTexts.Add "User input is a keyword", 1
        m_KwTexts.Add AL_FromCodes("U+4F7F;U+7528;U+8005;U+8F38;U+5165;U+7684;U+662F;U+95DC;U+9375;U+5B57"), 1
        AL_Sync
        If m_Cur.Exists("sys.keywordError") Then
            parts = Split(m_Cur("sys.keywordError"), "|")
            For i = LBound(parts) To UBound(parts)
                If Len(parts(i)) > 0 Then If Not m_KwTexts.Exists(parts(i)) Then m_KwTexts.Add parts(i), 1
            Next i
        End If
    End If
    If m_KwTexts.Exists(d) Then
        AL_IsKeywordError = True
        If Err.Number <> 0 Then SaveSetting APP_NAME, SEC_APP, "KeywordErrNumber", CStr(Err.Number)   ' learn it
        Exit Function
    End If
    ' learned from an earlier successful match
    If Err.Number = Val(GetSetting(APP_NAME, SEC_APP, "KeywordErrNumber", "0")) And Err.Number <> 0 Then
        AL_IsKeywordError = True
    End If
End Function

Private Function AL_FromCodes(ByVal s As String) As String
    Dim p() As String, i As Long, r As String
    p = Split(s, ";")
    For i = LBound(p) To UBound(p)
        r = r & ChrW(CLng("&H" & Mid$(p(i), 3)))
    Next i
    AL_FromCodes = r
End Function

'------------------------------------------------------------------------------
' Language chooser (command line, language independent)
'   -vbarun AL_PickLanguage
'------------------------------------------------------------------------------
Public Sub AL_PickLanguage()
    Dim f As String, code As String, names As Object, kw As String, i As Long
    Dim d As Object, listTxt As String, ans As String, cur As String, fo As Object
    Set names = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each fo In CreateObject("Scripting.FileSystemObject").GetFolder(AL_LangDir()).Files
        If LCase$(Right$(fo.Name, 4)) = ".lng" Then
            code = Left$(fo.Name, Len(fo.Name) - 4)
            If Left$(code, 1) <> "_" Then
                Set d = AL_LoadFile(code)
                If d.Exists("@native") Then names(code) = d("@native") Else names(code) = code
            End If
        End If
    Next fo
    On Error GoTo 0
    If names.Count = 0 Then Exit Sub
    cur = AL_CurrentLanguage()
    kw = ""
    For i = 0 To names.Count - 1
        kw = kw & IIf(Len(kw) > 0, " ", "") & Replace(names.Keys()(i), "-", "_")
        listTxt = listTxt & IIf(Len(listTxt) > 0, " / ", "") & names.Keys()(i) & "=" & names.Items()(i)
    Next i
    On Error Resume Next
    ThisDrawing.Utility.InitializeUserInput 0, kw
    ans = ThisDrawing.Utility.GetKeyword(vbLf & AL_T("sys.pickLanguage") & " [" & Replace(kw, " ", "/") & "] <" & Replace(cur, "-", "_") & ">: ")
    If Err.Number <> 0 Then Err.Clear: Exit Sub
    On Error GoTo 0
    If Len(ans) = 0 Then Exit Sub
    ans = Replace(ans, "_", "-")
    For i = 0 To names.Count - 1
        If StrComp(names.Keys()(i), ans, vbTextCompare) = 0 Then AL_SetLanguage names.Keys()(i): Exit For
    Next i
    ThisDrawing.Utility.Prompt vbLf & AL_T("sys.languageSet") & " " & AL_CurrentLanguage() & vbLf
End Sub

Public Sub AL_ToggleLanguage()
    ' quick en <-> zh-TW switch used by the toolbar
    If AL_CurrentLanguage() = "en" Then AL_SetLanguage "zh-TW" Else AL_SetLanguage "en"
End Sub

Public Sub AL_SetDumpMode(ByVal b As Boolean)
    AL_DumpMode = b
End Sub

'------------------------------------------------------------------------------
' Length guards for AutoCAD user-input calls.
'   A prompt / keyword string that is too long can make AutoCAD crash inside
'   GetPoint / InitializeUserInput (seen with an English prompt of ~340 bytes; the
'   Chinese one of 246 bytes was fine).  English text is longer than Chinese, so every
'   long prompt goes through AL_Prompt, every keyword list through AL_Keywords.
'   Strings are measured in ANSI bytes (a Chinese character = 2 bytes on zh-TW Windows).
'------------------------------------------------------------------------------
Private Const AL_MAX_PROMPT_BYTES As Long = 240
Private Const AL_MAX_KEYWORD_BYTES As Long = 240

Private Function AL_AnsiLen(ByVal s As String) As Long
    AL_AnsiLen = LenB(StrConv(s, vbFromUnicode))
End Function

' longest left part of s that fits maxBytes, cut back to the last separator
Private Function AL_ClipAnsi(ByVal s As String, ByVal maxBytes As Long, ByVal seps As String) As String
    Dim n As Long, i As Long
    If AL_AnsiLen(s) <= maxBytes Then AL_ClipAnsi = s: Exit Function
    n = Len(s)
    Do While n > 0
        If AL_AnsiLen(Left$(s, n)) <= maxBytes Then Exit Do
        n = n - 1
    Loop
    For i = n To 1 Step -1
        If InStr(seps, Mid$(s, i, 1)) > 0 Then n = i - 1: Exit For
    Next i
    AL_ClipAnsi = Left$(s, n)
End Function

' prompt for GetPoint / GetKeyword / GetInteger ...  (cut at a "/" or space, closed with "...]: ")
Public Function AL_Prompt(ByVal s As String) As String
    Dim r As String
    r = AL_ClipAnsi(s, AL_MAX_PROMPT_BYTES - 8, "/ ")
    If r <> s Then
        r = r & "..."
        If InStr(s, "[") > 0 And InStr(r, "]") = 0 Then r = r & "]"
        r = r & ": "
    End If
    AL_Prompt = r
End Function

' keyword list for InitializeUserInput (cut between two keywords)
Public Function AL_Keywords(ByVal s As String) As String
    AL_Keywords = Trim$(AL_ClipAnsi(s, AL_MAX_KEYWORD_BYTES, " "))
End Function
