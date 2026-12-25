Sub setupNew()
    Call CreateAlignmentToolbar
End Sub
Sub setup()
    ' This example finds the names of the all toolbars in the first menu group.
    Dim VersionString As String
    
    VersionString = "3.0"
    

    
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
    
'    Open datapath + "Version2014.txt" For Input As #1
'        Line Input #1, Verstr
'        If Verstr > VersionString Then
'        ret = MsgBox("The Alignment Toolbar program has an update, version " + Verstr + ". Exit AutoCAD and update?", vbYesNo, "Alignment Toolbar")
'            If ret = vbYes Then
'                Shell datapath + "update2014.bat"
'                Application.Quit
'                Exit Sub
'            End If
'        End If
'    Close #1

    
    Set toolbarCollection = ThisDrawing.Application.MenuGroups.Item("ACAD").Toolbars
    toolbarNames = ""
    bInstalled = False
    For Each toolbar In toolbarCollection
        If toolbar.name = AL_Name("toolbar.legacyName") Then
            'bYesNo = MsgBox("The Alignment Toolbar already exists." + vbCrLf + "Reinstall it?", vbYesNo)
            Exit Sub
            If bYesNo = 6 Then
                toolbar.Delete
                Set newToolbar = toolbarCollection.Add(AL_Name("toolbar.legacyName"))
                bInstalled = True
                Open AL_ANSIPath(datapath + "AlignmentToolbar.txt") For Input As #1
                Line Input #1, strPath
                strPath = datapath
                Do
                    Line Input #1, strName
                    Line Input #1, strHelp
                    Line Input #1, strMacro
                    Line Input #1, strsmallicon
                    Line Input #1, strbigicon
                    Set Newbotton = newToolbar.AddToolbarButton("", strName, strHelp, strMacro)
                    Newbotton.SetBitmaps strPath + strsmallicon, strPath + strbigicon
                Loop Until EOF(1)
                Close #1
            Else
               bInstalled = True
            End If
        End If
    Next toolbar
    
    
    If Not bInstalled Then
                Set newToolbar = toolbarCollection.Add(AL_Name("toolbar.legacyName"))
                bInstalled = True
                Open AL_ANSIPath(datapath + "AlignmentToolbar.txt") For Input As #1
                Line Input #1, strPath
                strPath = ProgramPath + "\AlignmentTools\Program\ACADTOOLBAR\"
                i = 1
                Do
                    Line Input #1, strName
                    Line Input #1, strHelp
                    Line Input #1, strMacro
                    Line Input #1, strsmallicon
                    Line Input #1, strbigicon
                    Set Newbotton = newToolbar.AddToolbarButton("", strName, strHelp, strMacro)
                    Newbotton.SetBitmaps strPath + strsmallicon, strPath + strbigicon
                Loop Until EOF(1)
                Close #1
    End If
    
    newToolbar.Dock acToolbarDockBottom
    newToolbar.Left = 0
    newToolbar.top = 1
    
    ThisDrawing.Application.MenuGroups.Item("ACAD").Save acMenuFileSource
    ThisDrawing.Application.Update
    
    
End Sub
