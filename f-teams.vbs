Set wsc = CreateObject("Wscript.Shell")
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
Set fso = CreateObject("Scripting.FileSystemObject")

ACTIVE_START_HOUR = 6
ACTIVE_END_HOUR = 19
CLOSE_RANDOM_RANGE_MINUTES = 15
KEY_INTERVAL_MINUTES = 5
CHECK_INTERVAL_SECONDS = 60

Randomize

scriptPath = WScript.ScriptFullName
lockPath = fso.BuildPath(wsc.ExpandEnvironmentStrings("%TEMP%"), "f-teams.vbs.lock")
currentPid = GetCurrentScriptPid(wmi, scriptPath)

If fso.FileExists(lockPath) Then
  StopSavedScript wmi, fso, lockPath, scriptPath
  StopOtherScriptCopies wmi, scriptPath, currentPid
  CloseTeams wmi
  fso.DeleteFile lockPath, True
  WScript.Quit
End If

If StopOtherScriptCopies(wmi, scriptPath, currentPid) Then
  CloseTeams wmi
  WScript.Quit
End If

If Not IsActiveHours() Then
  CloseTeams wmi
  WScript.Quit
End If

closeAt = GetRandomCloseAt()

If Now >= closeAt Then
  CloseTeams wmi
  WScript.Quit
End If

Set lockFile = fso.CreateTextFile(lockPath, True)
lockFile.WriteLine currentPid
lockFile.Close

If Not IsTeamsRunning(wmi) Then
  StartTeams wsc
End If

nextKeyAt = DateAdd("n", KEY_INTERVAL_MINUTES, Now)

Do
  WScript.Sleep(CHECK_INTERVAL_SECONDS*1000)

  If Now >= closeAt Then
    CloseTeams wmi
    fso.DeleteFile lockPath, True
    WScript.Quit
  End If

  If Now >= nextKeyAt Then
    wsc.SendKeys("{F13}")
    nextKeyAt = DateAdd("n", KEY_INTERVAL_MINUTES, Now)
  End If
Loop

Function GetCurrentScriptPid(wmi, scriptPath)
  newestDate = ""
  newestPid = ""

  Set processes = wmi.ExecQuery("Select * From Win32_Process Where Name = 'wscript.exe' Or Name = 'cscript.exe'")
  For Each process In processes
    If IsScriptProcess(process, scriptPath) Then
      If newestDate = "" Or process.CreationDate > newestDate Then
        newestDate = process.CreationDate
        newestPid = process.ProcessId
      End If
    End If
  Next

  GetCurrentScriptPid = newestPid
End Function

Function IsScriptProcess(process, scriptPath)
  IsScriptProcess = False

  If Not IsNull(process.CommandLine) Then
    If InStr(1, process.CommandLine, scriptPath, vbTextCompare) > 0 Then
      IsScriptProcess = True
    End If
  End If
End Function

Sub StopSavedScript(wmi, fso, lockPath, scriptPath)
  On Error Resume Next
  Set lockFile = fso.OpenTextFile(lockPath, 1)
  savedPid = Trim(lockFile.ReadAll)
  lockFile.Close

  If IsNumeric(savedPid) Then
    Set processes = wmi.ExecQuery("Select * From Win32_Process Where ProcessId = " & CLng(savedPid))
    For Each process In processes
      If IsScriptProcess(process, scriptPath) Then
        process.Terminate
      End If
    Next
  End If
  On Error GoTo 0
End Sub

Function StopOtherScriptCopies(wmi, scriptPath, currentPid)
  stopped = False

  Set processes = wmi.ExecQuery("Select * From Win32_Process Where Name = 'wscript.exe' Or Name = 'cscript.exe'")
  For Each process In processes
    If IsScriptProcess(process, scriptPath) Then
      If CStr(process.ProcessId) <> CStr(currentPid) Then
        process.Terminate
        stopped = True
      End If
    End If
  Next

  StopOtherScriptCopies = stopped
End Function

Function IsTeamsRunning(wmi)
  Set teamsProcesses = wmi.ExecQuery("Select * From Win32_Process Where Name = 'ms-teams.exe' Or Name = 'Teams.exe'")
  IsTeamsRunning = teamsProcesses.Count > 0
End Function

Function IsActiveHours()
  currentHour = Hour(Now)
  IsActiveHours = currentHour >= ACTIVE_START_HOUR And currentHour < ACTIVE_END_HOUR
End Function

Function GetRandomCloseAt()
  windowStartAt = DateAdd("n", (ACTIVE_END_HOUR * 60) - CLOSE_RANDOM_RANGE_MINUTES, Date)
  windowEndAt = DateAdd("n", (ACTIVE_END_HOUR * 60) + CLOSE_RANDOM_RANGE_MINUTES, Date)
  earliestCloseAt = windowStartAt

  If Now > earliestCloseAt Then
    earliestCloseAt = DateAdd("s", 1, Now)
  End If

  randomSeconds = Int((DateDiff("s", earliestCloseAt, windowEndAt) + 1) * Rnd)
  GetRandomCloseAt = DateAdd("s", randomSeconds, earliestCloseAt)
End Function

Sub StartTeams(wsc)
  On Error Resume Next
  wsc.Run "ms-teams.exe", 0, False

  If Err.Number <> 0 Then
    Err.Clear
    wsc.Run "msteams:", 0, False
  End If
  On Error GoTo 0
End Sub

Sub CloseTeams(wmi)
  Set teamsProcesses = wmi.ExecQuery("Select * From Win32_Process Where Name = 'ms-teams.exe' Or Name = 'Teams.exe'")
  For Each process In teamsProcesses
    process.Terminate
  Next
End Sub
