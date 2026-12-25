Sub CreateAlignmentToolbar()
    Dim VersionString As String
    
    VersionString = "3.0"
    
    ToolBarsScrFile = "AlignmentToolbar2.txt"
    
    Dim toolbarNames As String
    Dim toolbarCollection As AcadToolbars
    Dim toolbar As AcadToolbar
    Dim newToolbar As AcadToolbar
    Dim Newbotton As AcadToolbarItem
    Dim bYesNo As Integer
    Dim bInstalled As Boolean
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    datapath = ProgramPath + "\AlignmentTools\Program\ACADTOOLBAR\"
    
    Set toolbarCollection = ThisDrawing.Application.MenuGroups.Item(0).Toolbars
    toolbarNames = ""
    bInstalled = False
    'Clear the existing toolbar if any
    
    Open AL_ANSIPath(datapath + ToolBarsScrFile) For Input As #1
    Line Input #1, strPath
    strPath = ProgramPath + "\AlignmentTools\Program\ACADTOOLBAR\"
    Do
        Line Input #1, strName
        If Left(strName, 1) = "[" Then
           strName = Mid(strName, 2, Len(strName) - 2)
           DelToolBar strName
        End If
    Loop Until EOF(1)
    Close #1
    
    'Install or re-install toolbars
    If Not bInstalled Then
        bInstalled = True
        Open AL_ANSIPath(datapath + ToolBarsScrFile) For Input As #1
        Line Input #1, strPath
        strPath = ProgramPath + "\AlignmentTools\Program\ACADTOOLBAR\"
        i = 0
        Do
            Line Input #1, strName
            If Left(strName, 1) = "[" Then
                If Not (newToolbar Is Nothing) Then newToolbar.Visible = False 'Hide all toolbar for flyouts.
                strName = Mid(strName, 2, Len(strName) - 2)
                Set newToolbar = toolbarCollection.Add(strName)
            Else
                Line Input #1, strHelp
                Line Input #1, strMacro
                Line Input #1, strsmallicon
                Line Input #1, strbigicon
                If strName = "Flyout" Then
                    strHelp = "Flyout" + Format(i, "00")
                    Set Newbotton = newToolbar.AddToolbarButton(newToolbar.Count + 1, strHelp, strHelp, " ", True)
                    Newbotton.AttachToolbarToFlyout "ACAD", strMacro
                    i = i + 1
                Else
                    Set Newbotton = newToolbar.AddToolbarButton("", strName, strHelp, strMacro)
                    Newbotton.SetBitmaps strPath + strsmallicon, strPath + strbigicon
                End If
            End If
        Loop Until EOF(1)
        Close #1
    End If
    
    newToolbar.Dock acToolbarDockBottom
    newToolbar.Left = 0
    newToolbar.top = 1
    
    ThisDrawing.Application.MenuGroups.Item("ACAD").Save acMenuFileSource
    ThisDrawing.Application.Update
End Sub


Sub DelToolBar(strName)
    Set toolbarCollection = ThisDrawing.Application.MenuGroups.Item("ACAD").Toolbars
    For Each toolbar In toolbarCollection
        If toolbar.name = strName Then
            toolbar.Delete
            Exit Sub
        End If
    Next
End Sub
