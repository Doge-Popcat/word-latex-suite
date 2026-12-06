' Starts the Word LaTeX Suite pane server without a console window.
Set shell = CreateObject("WScript.Shell")
shell.CurrentDirectory = "D:\Answer\Programming\word-latex-suite"
shell.Run """C:\Program Files\nodejs\node.exe"" ""D:\Answer\Programming\word-latex-suite\tools\serve.mjs"" 3001", 0, False
