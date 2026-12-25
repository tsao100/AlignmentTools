Public Sub UpdateALDPro()
    mypath = AL_UpdateRoot() & "AlignmentTools\DataTable\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If (fso.FileExists(mypath + "ALDVersion.txt")) Then
        ALDVersion = GetSetting(appName:="AlignmentTools", Section:="VersionControl", _
                       key:="ALDVersion", Default:="2017/06/02 11:21:02")
                       FileNumber = FreeFile
        Open AL_ANSIPath(mypath + "ALDVersion.txt") For Input As FileNumber
            Line Input #FileNumber, NewVersion
        Close FileNumber
        If NewVersion > ALDVersion Then
            RetVal = MsgBox(AL_T("msg.newAlignmentDataIsAvailable"), vbYesNoCancel, AL_T("msg.newAlignmentDataFiles"))
            If RetVal = vbYes Then
                Call updateALD(ALDVersion)
            End If
        End If
    End If
    
'Program update
    mypath = AL_UpdateRoot() & "AlignmentTools\Program\"
    If (fso.FileExists(mypath + "ProVersion.txt")) Then
        ProVersion = GetSetting(appName:="AlignmentTools", Section:="VersionControl", _
                       key:="ProVersion", Default:="2017/06/02 11:21:02")
                       FileNumber = FreeFile
        Open AL_ANSIPath(mypath + "ProVersion.txt") For Input As FileNumber
            Line Input #FileNumber, NewVersion
        Close FileNumber
        If NewVersion > ProVersion Then
            RetVal = MsgBox(AL_T("msg.aProgramUpdateIsAvailable"), vbYesNoCancel, AL_T("msg.newAlignmentProgram"))
            If RetVal = vbYes Then
                works = AL_UpdateRoot() & "ProgramUpdate.exe"
                Shell works
                FileNumber = FreeFile
                Open AL_ANSIPath(mypath + "ProUpdatedUser.txt") For Append As FileNumber
                    Print #FileNumber, Environ("username") & " " & NewVersion
                Close FileNumber
                Application.Quit
            End If
        End If
    End If
    
    If Not (fso.FolderExists(AL_Dir("Plot"))) Then
        MkDir AL_Dir("Plot")
    End If
End Sub

Sub updateALD(CurrentVer)
    ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                   key:="Path", Default:="D:")

    SourceAldpath = AL_UpdateRoot() & "AlignmentTools\DataTable\"
    DestinationAldPath = ProgramPath + "\AlignmentTools\DataTable\"
    msgstr = AL_T("txt.theFollowingAlignmentFilesWere")
    Open AL_ANSIPath(SourceAldpath + "ALDHistory.txt") For Input As #1
    Do While Not EOF(1)
        Line Input #1, AldItem
        AldName = getAldname(AldItem)
        Aldver = getVer(AldItem)
        If Aldver > CurrentVer Then
            FileCopy AL_ANSIPath(SourceAldpath + AldName), AL_ANSIPath(DestinationAldPath + AldName)
            msgstr = msgstr + vbCrLf + AldName + AL_T("txt.version") + Aldver
        End If
    Loop
    Close #1
    SaveSetting "AlignmentTools", "VersionControl", "ALDVersion", Aldver
    MsgBox msgstr
End Sub


Function getAldname(AldItem)
    a = InStr(AldItem, Chr(9))
    getAldname = Left(AldItem, a - 1)
End Function

Function getVer(AldItem)
    a = InStr(AldItem, Chr(9))
    getVer = Right(AldItem, Len(AldItem) - a)
End Function

Sub ExecuteBatchFile()
    SourceAldpath = AL_UpdateRoot() & "AlignmentTools\"
    
        'Shell SourceAldpath + "1.bat", vbNormalFocus 'test line
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not (fso.FileExists(SourceAldpath + "EnableBatchExecution.txt")) Then
        Exit Sub
    End If
    
    Open AL_ANSIPath(SourceAldpath + "EnableBatchExecution.txt") For Input As #1
        Line Input #1, TextValue
        Line Input #1, Executions
    Close #1
    
    PreviousExecutions = GetSetting("AlignmentTools", "VersionControl", "Executed", "000")
    
    If TextValue = "Enabled" And Executions <> PreviousExecutions Then
        Shell SourceAldpath + "AldFileManage.bat", vbNormalFocus
        SaveSetting "AlignmentTools", "VersionControl", "Executed", Executions
    End If
End Sub
