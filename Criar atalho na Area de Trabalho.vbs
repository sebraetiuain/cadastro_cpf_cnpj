Option Explicit
Dim shell, fso, pasta, atalho
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
pasta = fso.GetParentFolderName(WScript.ScriptFullName)
Set atalho = shell.CreateShortcut(shell.SpecialFolders("Desktop") & "\Consulta CPF-CNPJ.lnk")
atalho.TargetPath = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\wscript.exe"
atalho.Arguments = """" & pasta & "\Abrir Consulta CPF-CNPJ.vbs"""
atalho.WorkingDirectory = pasta
atalho.IconLocation = pasta & "\consulta\icone.ico"
atalho.Description = "Consulta de situacao cadastral de CPF/CNPJ no FOCO"
atalho.Save
MsgBox "Atalho ""Consulta CPF-CNPJ"" criado na Area de Trabalho.", 64, "Consulta CPF/CNPJ"
