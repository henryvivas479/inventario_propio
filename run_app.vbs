Set WshShell = CreateObject("WScript.Shell")

' 1. Start the python server using pythonw.exe (hides command window)
' We run it relative to the script's directory
ScriptPath = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = ScriptPath

' Try pythonw first, then python if pythonw is not found
WshShell.Run "pythonw.exe server.py", 0, false

' 2. Wait 1.5 seconds for the server to initialize
WScript.Sleep 1500

' 3. Open the default web browser to the server URL
WshShell.Run "cmd.exe /c start http://localhost:8000", 0, false
