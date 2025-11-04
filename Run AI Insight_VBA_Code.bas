Attribute VB_Name = "Module1"

Sub RunGeminiAIInsight1()
    On Error GoTo ErrHandler
    Dim objShell As Object
    Dim pythonExe As String
    Dim scriptPath As String
    Dim folderPath As String
    Dim cmd As String
    Dim returnCode As Long

    ' === Update your paths below ===
    folderPath = "C:\Users\shaba\Documents\AI Learnings\AI based Expense Tracker\"
    pythonExe = "C:\Users\shaba\AppData\Local\Programs\Python\Python313\python.exe"
    scriptPath = folderPath & "analyze_expenses_gemini.py"
    ' ===============================

    ' Check if script exists
    If Dir(scriptPath) = "" Then
        MsgBox "? Python script not found at: " & scriptPath, vbCritical
        Exit Sub
    End If

    ' Build command string
    cmd = """" & pythonExe & """ """ & scriptPath & """"
    Debug.Print "Running command: " & cmd

    ' Create shell and run Python
    Set objShell = CreateObject("WScript.Shell")
    returnCode = objShell.Run(cmd, 1, True)

    If returnCode = 0 Then
        MsgBox "? AI Summary generated successfully!", vbInformation
    Else
        MsgBox "?? Python script exited with code " & returnCode, vbExclamation
    End If

    Exit Sub

ErrHandler:
    MsgBox "? Error running macro: " & Err.Description, vbCritical
End Sub

