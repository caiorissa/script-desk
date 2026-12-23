$ErrorActionPreference = 'Stop'

$agora = (Get-Date).ToString('dd/MM/yyyy HH:mm:ss')
$mensagem = "Teste Gestec Desk OK! Maquina: $env:COMPUTERNAME ($agora)"

$msgExe = @(
  "$env:SystemRoot\System32\msg.exe",
  "$env:SystemRoot\Sysnative\msg.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if ($msgExe) {
  & $msgExe * /TIME:30 $mensagem
  Write-Output "Aviso enviado para a tela via msg.exe: $mensagem"
} elseif ([Environment]::UserInteractive) {
  $shell = New-Object -ComObject WScript.Shell
  $null = $shell.Popup($mensagem, 30, 'Gestec Desk', 64)
  Write-Output "Aviso exibido via Popup: $mensagem"
} else {
  Write-Output "msg.exe nao encontrado nesta edicao do Windows e a sessao nao e interativa."
  exit 1
}

exit 0
