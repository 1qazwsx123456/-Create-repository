Option Explicit

Dim fso, shell, baseDir, launcherPath
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
launcherPath = FindLauncher(baseDir)

If launcherPath = "" Then
    MsgBox "Could not find report-studio-launcher.exe. Please keep the package folder structure unchanged.", 16, "Report Studio"
    WScript.Quit 1
End If

shell.CurrentDirectory = fso.GetParentFolderName(launcherPath)
shell.Run """" & launcherPath & """", 1, False

Function FindLauncher(rootPath)
    Dim rootFolder, subFolder, candidate
    Set rootFolder = fso.GetFolder(rootPath)

    For Each subFolder In rootFolder.SubFolders
        candidate = fso.BuildPath(subFolder.Path, "report-studio-launcher.exe")
        If fso.FileExists(candidate) Then
            FindLauncher = candidate
            Exit Function
        End If
    Next

    FindLauncher = ""
End Function
