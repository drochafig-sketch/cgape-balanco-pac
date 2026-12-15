' Abre o CGAPE - BALANCO PAC a partir de uma copia local do .exe.
'
' Copia "CGAPE - BALANCO PAC.exe" desta pasta (rede) para
' %LOCALAPPDATA%\CGAPE\ quando ele for diferente da copia local, e roda a
' copia local apontando CGAPE_PASTA para esta pasta (onde ficam as
' planilhas). Assim ninguem prende o .exe da rede e ele pode ser atualizado
' a qualquer hora. Pedido do usuario em 17/11/2026.
'
' Aviso "Nao e possivel verificar quem criou este arquivo" (15/12/2026): o
' Windows trata a pasta da rede como internet, porque o caminho usa o IP do
' servidor (\\10.14.246.12\...), e pergunta antes de abrir qualquer script de
' la. Solucao sem mexer na seguranca do Windows: aberto pela rede, este
' script se copia para %LOCALAPPDATA%\CGAPE e cria o atalho "CGAPE - Balanco
' PAC" na Area de Trabalho. O atalho abre a copia local, sem o aviso; ele so
' aparece na primeira vez. A copia local le em pasta_da_rede.txt onde esta a
' pasta e se atualiza sozinha quando este arquivo muda.
Option Explicit
Dim fso, sh, pasta, origem, destDir, destino, copiar, fo, fd
Dim esteScript, scriptLocal, arqPasta, doAtalho, atalhoNovo
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
esteScript = WScript.ScriptFullName
pasta = fso.GetParentFolderName(esteScript)
destDir = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\CGAPE"
scriptLocal = destDir & "\ABRIR CGAPE - BALANCO PAC.vbs"
arqPasta = destDir & "\pasta_da_rede.txt"
atalhoNovo = False
doAtalho = (LCase(esteScript) = LCase(scriptLocal))
If doAtalho Then
  pasta = LerPasta()
  If pasta = "" Or Not fso.FolderExists(pasta) Then
    MsgBox "Nao consegui acessar a pasta do painel na rede:" & vbCrLf & pasta & vbCrLf & vbCrLf & _
      "Verifique se o computador esta na rede do trabalho (ou com a VPN ligada) e tente de novo.", _
      vbExclamation, "CGAPE - BALANCO PAC"
    WScript.Quit 1
  End If
End If
origem = pasta & "\CGAPE - BALANCO PAC.exe"
' Se o .exe de dist\ (build mais recente) for mais novo, usa ele: assim a
' versao nova vale mesmo com o .exe da pasta preso por alguem que o abriu
' direto (pedido do usuario em 17/11/2026).
Dim origemDist
origemDist = pasta & "\dist\CGAPE - BALANCO PAC.exe"
If fso.FileExists(origemDist) Then
  If Not fso.FileExists(origem) Then
    origem = origemDist
  ElseIf fso.GetFile(origemDist).DateLastModified > fso.GetFile(origem).DateLastModified Then
    origem = origemDist
  End If
End If
destino = destDir & "\CGAPE - BALANCO PAC.exe"

If Not fso.FileExists(origem) Then
  MsgBox "Nao encontrei o programa:" & vbCrLf & origem, vbExclamation, "CGAPE - BALANCO PAC"
  WScript.Quit 1
End If
If Not fso.FolderExists(destDir) Then fso.CreateFolder destDir

' Uma falha aqui (Area de Trabalho bloqueada etc.) nao impede de abrir
On Error Resume Next
If doAtalho Then
  AtualizarScriptLocal pasta & "\" & fso.GetFileName(scriptLocal)
ElseIf NaRede(pasta) Then
  InstalarAtalho
End If
Err.Clear
On Error GoTo 0

copiar = True
If fso.FileExists(destino) Then
  Set fo = fso.GetFile(origem)
  Set fd = fso.GetFile(destino)
  copiar = (fo.Size <> fd.Size) Or (fo.DateLastModified <> fd.DateLastModified)
End If
If copiar Then
  On Error Resume Next
  fso.CopyFile origem, destino, True
  If Err.Number <> 0 Then
    ' copia local em uso (programa ja aberto neste computador): segue com ela
    Err.Clear
    If Not fso.FileExists(destino) Then
      On Error GoTo 0
      MsgBox "Nao consegui copiar o programa para este computador.", vbExclamation, "CGAPE - BALANCO PAC"
      WScript.Quit 1
    End If
  End If
  On Error GoTo 0
End If

sh.Environment("PROCESS")("CGAPE_PASTA") = pasta
sh.CurrentDirectory = pasta
sh.Run """" & destino & """", 1, False

If atalhoNovo Then
  MsgBox "Criei o atalho ""CGAPE - Balanco PAC"" na sua Area de Trabalho." & vbCrLf & vbCrLf & _
    "Da proxima vez, abra por ele: o aviso de seguranca do Windows nao aparece mais." & vbCrLf & vbCrLf & _
    "O painel ja esta abrindo, aguarde alguns segundos.", vbInformation, "CGAPE - BALANCO PAC"
End If

' ---------------------------------------------------------------------------
Function NaRede(caminho)
  NaRede = (Left(caminho, 2) = "\\")
  If Not NaRede Then NaRede = (fso.GetDrive(fso.GetDriveName(caminho)).DriveType = 3)
End Function

Function LerPasta()
  Dim f
  LerPasta = ""
  If Not fso.FileExists(arqPasta) Then Exit Function
  Set f = fso.OpenTextFile(arqPasta, 1, False, -1)
  If Not f.AtEndOfStream Then LerPasta = Trim(f.ReadLine)
  f.Close
End Function

Sub AtualizarScriptLocal(origemScript)
  If Not fso.FileExists(origemScript) Then Exit Sub
  If fso.FileExists(scriptLocal) Then
    If fso.GetFile(origemScript).Size = fso.GetFile(scriptLocal).Size And _
       fso.GetFile(origemScript).DateLastModified = fso.GetFile(scriptLocal).DateLastModified Then Exit Sub
  End If
  fso.CopyFile origemScript, scriptLocal, True
End Sub

Sub InstalarAtalho()
  Dim f, atalho, caminhoAtalho
  AtualizarScriptLocal esteScript
  If Not fso.FileExists(scriptLocal) Then Exit Sub
  If LCase(LerPasta()) <> LCase(pasta) Then
    Set f = fso.CreateTextFile(arqPasta, True, True)   ' Unicode: a pasta tem acento
    f.WriteLine pasta
    f.Close
  End If
  caminhoAtalho = sh.SpecialFolders("Desktop") & "\CGAPE - Balanco PAC.lnk"
  If fso.FileExists(caminhoAtalho) Then Exit Sub
  Set atalho = sh.CreateShortcut(caminhoAtalho)
  atalho.TargetPath = sh.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\wscript.exe"
  atalho.Arguments = """" & scriptLocal & """"
  atalho.WorkingDirectory = destDir
  atalho.IconLocation = destino & ",0"
  atalho.Description = "Balanco PAC e Acoes em Monitoramento"
  atalho.Save
  atalhoNovo = fso.FileExists(caminhoAtalho)
End Sub
