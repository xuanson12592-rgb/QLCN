' Chay moi 5 phut qua Task Scheduler (CanhBaoZalo_GiamSat): neu bot canh bao khong con chay thi mo lai.
Dim sh, fso, dir, procs
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
Set procs = GetObject("winmgmts:\\.\root\cimv2").ExecQuery( _
  "Select ProcessId from Win32_Process Where (Name = 'python.exe' or Name = 'cmd.exe') and " & _
  "(CommandLine like '%foxone[_]zalo.py%' or CommandLine like '%chay[_]canh[_]bao.bat%')")
If procs.Count = 0 Then
  sh.CurrentDirectory = dir
  sh.Run "cmd /c """ & dir & "\chay_canh_bao.bat""", 0, False
End If
