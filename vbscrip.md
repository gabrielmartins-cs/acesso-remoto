O arquivo VBScript consegue executar códigos de forma oculta: 

ex: 

Set WshShell = CreateObject("WScript.Shell")
WshShell.Run chr(34) & "C:\Caminho\Para\Seu\Arquivo.bat" & Chr(34), 0
Set WshShell = Nothing

tem como inserir dentro de uma tarefa agendada: 

' Configurações principais (altere conforme necessário)
nomeTarefa = "MeuScriptOculto"
caminhoBat = "C:\Caminho\Para\Seu\Arquivo.bat"

' Conecta ao Agendador de Tarefas do Windows
Set service = CreateObject("Schedule.Service")
service.Connect()

Set rootFolder = service.GetFolder("\")
Set taskDef = service.NewTask(0)

' Define a tarefa como ativa e oculta
taskDef.Settings.Enabled = True
taskDef.Settings.Hidden = True

' Disparador: 9 = Ao fazer logon no Windows
Set trigger = taskDef.Triggers.Create(9)

' Ação: 0 = Executar um programa (usa PowerShell oculto para chamar o .bat)
Set action = taskDef.Actions.Create(0)
action.Path = "powershell.exe"
action.Arguments = "-WindowStyle Hidden -Command ""Start-Process '" & caminhoBat & "' -WindowStyle Hidden"""

' Registra a tarefa para o usuário atual (6 = Criar/Atualizar, 3 = Logon interativo)
rootFolder.RegisterTaskDefinition nomeTarefa, taskDef, 6, "", "", 3

MsgBox "Tarefa '" & nomeTarefa & "' criada com sucesso no Agendador!", vbInformation, "Concluído"


Um VBScript pode criar um arquivo .bat do zero usando o objeto Scripting.FileSystemObject e executá-lo em seguida (de forma visível ou oculta) usando o WScript.Shell.




