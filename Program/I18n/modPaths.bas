Attribute VB_Name = "modPaths"
Option Explicit
'==============================================================================
' modPaths  -  every folder / data name of AlignmentTools comes from here.
'
'   Registry (HKCU\Software\VB and VBA Program Settings\AlignmentTools\AppData)
'     Path          drive/folder that contains \AlignmentTools     (default "D:")
'     WorkDir       default work folder                            (default Desktop)
'     UpdateSource  network folder of the update server            (default empty = no update)
'
'   AL_Root()         <Path>\AlignmentTools                (no trailing backslash)
'   AL_Dir("Blocks")  <Path>\AlignmentTools\Blocks\        (Program, ini, DataTable,
'                     Blocks, Templates, Output, Plot ...)  Output and Plot are created
'   AL_Name(key)      data names that must keep matching existing drawings
'                     (block names, route names ...)  -> Program\Config\names.ini (UTF-8)
'
'   Pure ASCII: works on every Windows code page.
'==============================================================================
Private Const APP_NAME As String = "AlignmentTools"
Private Const SEC_APP As String = "AppData"
Private m_Names As Object

' directory listing cache of DirFirst / DirNext
Private mDirNames() As String
Private mDirCount As Long
Private mDirPos As Long

Public Function AL_Root() As String
    AL_Root = GetSetting(APP_NAME, SEC_APP, "Path", "D:") & "\AlignmentTools"
End Function

Public Function AL_Dir(ByVal subDir As String) As String
    Dim p As String, fso As Object
    p = AL_Root() & "\" & subDir & "\"
    Select Case LCase$(subDir)
        Case "output", "plot"
            On Error Resume Next
            Set fso = CreateObject("Scripting.FileSystemObject")
            If Not fso.FolderExists(p) Then fso.CreateFolder p
            On Error GoTo 0
    End Select
    AL_Dir = p
End Function

Public Function AL_WorkDir() As String
    Dim p As String
    p = GetSetting(APP_NAME, SEC_APP, "WorkDir", "")
    If Len(p) = 0 Then p = Environ$("USERPROFILE") & "\Desktop"
    AL_WorkDir = p
End Function

' Update server (empty setting = updates disabled)
Public Function AL_UpdateRoot() As String
    Dim p As String
    p = Trim$(GetSetting(APP_NAME, SEC_APP, "UpdateSource", ""))
    If Len(p) = 0 Then
        AL_UpdateRoot = "<no-update-source>\"
    Else
        If Right$(p, 1) <> "\" Then p = p & "\"
        AL_UpdateRoot = p
    End If
End Function

' Open a document with its associated program (replaces the hard coded EXCEL.EXE path)
Public Sub AL_OpenWithShell(ByVal fileName As String)
    CreateObject("WScript.Shell").Run """" & fileName & """", 1, False
End Sub

' Data names (UTF-8 file: key=value)
Public Function AL_Name(ByVal key As String) As String
    If m_Names Is Nothing Then AL_LoadNames
    If m_Names.Exists(key) Then AL_Name = m_Names(key)
End Function

Public Sub AL_ReloadNames()
    Set m_Names = Nothing
End Sub

Private Sub AL_LoadNames()
    Dim st As Object, txt As String, lines() As String, i As Long, ln As String, p As Long, fn As String
    Set m_Names = CreateObject("Scripting.Dictionary")
    fn = AL_Dir("Program") & "Config\names.ini"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(fn) Then
        fn = AL_LangDir() & "..\Config\names.ini"          ' relative to the DVB (see modI18n)
        If Not CreateObject("Scripting.FileSystemObject").FileExists(fn) Then Exit Sub
    End If
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile fn
    txt = st.ReadText
    st.Close
    lines = Split(Replace(txt, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = lines(i)
        If i = LBound(lines) And Len(ln) > 0 Then If AscW(Left$(ln, 1)) = &HFEFF Then ln = Mid$(ln, 2)
        If Len(ln) > 0 Then
            If Left$(ln, 1) <> ";" And Left$(ln, 1) <> "#" Then
                p = InStr(ln, "=")
                If p > 1 Then m_Names(Trim$(Left$(ln, p - 1))) = Mid$(ln, p + 1)
            End If
        End If
    Next i
End Sub

'==============================================================================
' Unicode safe file functions
'   VBA's Dir, GetAttr, Open, Kill ... convert the name to the ANSI code page of Windows.
'   On a non-Chinese Windows a Chinese file name becomes "???" (Dir) or "file not found".
'   DirFirst / DirNext        replace  Dir(pattern [, attr]) / Dir   (Scripting.FileSystemObject)
'   AL_IsDir(path)            replaces GetAttr(path) And vbDirectory
'   AL_ANSIPath(path)         use inside Open / Kill / FileCopy: unchanged when the code page can
'                             hold the name (zh-TW Windows), otherwise the 8.3 short path
'==============================================================================
Public Function DirFirst(ByVal pathName As String, Optional ByVal attributes As Long = 0) As String
    Dim fso As Object, fld As Object, f As Object, spec As String, dirPath As String
    Dim pat As String, a As Long, c As String
    mDirCount = 0: mDirPos = 0
    ReDim mDirNames(0 To 63)
    DirFirst = ""
    On Error GoTo Done
    Set fso = CreateObject("Scripting.FileSystemObject")
    c = Right$(pathName, 1)
    If c = "\" Or c = "/" Then
        dirPath = Left$(pathName, Len(pathName) - 1)
        spec = "*"
    Else
        dirPath = fso.GetParentFolderName(pathName)
        spec = fso.GetFileName(pathName)
    End If
    If Len(dirPath) = 0 Then dirPath = CurDir$
    If Len(dirPath) = 2 And Right$(dirPath, 1) = ":" Then dirPath = dirPath & "\"
    If Not fso.FolderExists(dirPath) Then GoTo Done
    pat = AL_DosPattern(spec)
    Set fld = fso.GetFolder(dirPath)
    For Each f In fld.Files
        a = f.Attributes
        If ((a And 2) = 0 Or (attributes And 2) <> 0) And ((a And 4) = 0 Or (attributes And 4) <> 0) Then
            If LCase$(f.Name) Like pat Then AL_DirAdd f.Name
        End If
    Next f
    If (attributes And 16) <> 0 Then                      ' vbDirectory: sub folders too
        For Each f In fld.SubFolders
            a = f.Attributes
            If ((a And 2) = 0 Or (attributes And 2) <> 0) And ((a And 4) = 0 Or (attributes And 4) <> 0) Then
                If LCase$(f.Name) Like pat Then AL_DirAdd f.Name
            End If
        Next f
    End If
    AL_DirSort
Done:
    On Error GoTo 0
    DirFirst = DirNext()
End Function

Public Function DirNext() As String
    If mDirPos < mDirCount Then
        DirNext = mDirNames(mDirPos)
        mDirPos = mDirPos + 1
    Else
        DirNext = ""
    End If
End Function

Private Sub AL_DirAdd(ByVal nm As String)
    If mDirCount > UBound(mDirNames) Then ReDim Preserve mDirNames(0 To 2 * (UBound(mDirNames) + 1) - 1)
    mDirNames(mDirCount) = nm
    mDirCount = mDirCount + 1
End Sub

' same order as the file system (upper case compare), so the lists look like those of Dir
Private Sub AL_DirSort()
    Dim i As Long, j As Long, v As String
    For i = 1 To mDirCount - 1
        v = mDirNames(i)
        j = i - 1
        Do While j >= 0
            If StrComp(UCase$(mDirNames(j)), UCase$(v), vbBinaryCompare) <= 0 Then Exit Do
            mDirNames(j + 1) = mDirNames(j)
            j = j - 1
        Loop
        mDirNames(j + 1) = v
    Next i
End Sub

' DOS wildcard (* ?) -> pattern of the Like operator (lower case)
Private Function AL_DosPattern(ByVal spec As String) As String
    spec = LCase$(spec)
    If spec = "*.*" Or Len(spec) = 0 Then spec = "*"
    spec = Replace(spec, "[", "[[]")
    spec = Replace(spec, "#", "[#]")
    AL_DosPattern = spec
End Function

Public Function AL_IsDir(ByVal p As String) As Boolean
    On Error Resume Next
    AL_IsDir = CreateObject("Scripting.FileSystemObject").FolderExists(p)
End Function

Public Function AL_ANSIPath(ByVal p As String) As String
    Dim fso As Object, i As Long, ascii As Boolean, parent As String, nm As String, sp As String
    AL_ANSIPath = p
    ascii = True
    For i = 1 To Len(p)
        If AscW(Mid$(p, i, 1)) > 127 Or AscW(Mid$(p, i, 1)) < 0 Then ascii = False: Exit For
    Next i
    If ascii Then Exit Function
    If StrConv(StrConv(p, vbFromUnicode), vbUnicode) = p Then Exit Function   ' the code page can hold the name
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    sp = ""
    If fso.FileExists(p) Then
        sp = fso.GetFile(p).ShortPath
    ElseIf fso.FolderExists(p) Then
        sp = fso.GetFolder(p).ShortPath
    Else
        parent = fso.GetParentFolderName(p): nm = fso.GetFileName(p)
        If fso.FolderExists(parent) Then
            sp = fso.GetFolder(parent).ShortPath
            If Right$(sp, 1) <> "\" Then sp = sp & "\"
            sp = sp & nm
        End If
    End If
    If Len(sp) > 0 Then AL_ANSIPath = sp
End Function
