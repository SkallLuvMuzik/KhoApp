Set ws = CreateObject("WScript.Shell")
folder = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))
ws.Run "cmd /c cd /d " & Chr(34) & folder & Chr(34) & " && chay_app.bat", 0, False