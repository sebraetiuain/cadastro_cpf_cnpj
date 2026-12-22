' Abre a Consulta CPF/CNPJ sem precisar de Python instalado.
' Na primeira vez (ou quando o Python da pasta mudar) prepara o Python portatil.
Option Explicit
Dim shell, fso, pasta, rt, py
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
pasta = fso.GetParentFolderName(WScript.ScriptFullName)
rt = pasta & "\runtime"
py = rt & "\pythonw.exe"
shell.CurrentDirectory = pasta

Function LerVersao(arq)
  LerVersao = ""
  If fso.FileExists(arq) Then
    Dim t: Set t = fso.OpenTextFile(arq, 1)
    If Not t.AtEndOfStream Then LerVersao = Trim(t.ReadLine)
    t.Close
  End If
End Function

If Not fso.FileExists(py) Or LerVersao(rt & "\versao.txt") <> LerVersao(pasta & "\pacote_python\versao.txt") Then
  If shell.Run("cmd /c """"" & pasta & "\preparar.bat""""", 1, True) <> 0 Then WScript.Quit 1
End If
shell.Run """" & py & """ """ & pasta & "\iniciar.py""", 1, False
