# M19 - Copia das vistorias do Google Drive para a pasta da rede da Defesa Civil
# Origem : pasta M19_VISTORIAS_REDE no "Meu Drive" (Google Drive para computador, conta da Defesa Civil)
# Destino: \\srv-dfs-01\SESMob\DefesaCivil\M19_VISTORIAS
# Roda a cada 15 minutos pela tarefa agendada "M19 - Copia vistorias para a rede".
# So copia arquivos novos ou mais recentes. Nunca apaga nada na pasta da rede.
$destino = '\\srv-dfs-01\SESMob\DefesaCivil\M19_VISTORIAS'
$pastaScript = Split-Path -Parent $MyInvocation.MyCommand.Path
$log = Join-Path $pastaScript 'm19_copia_rede.log'
function Registra($t) { Add-Content -Path $log -Value ((Get-Date -Format 'dd/MM/yyyy HH:mm:ss') + '  ' + $t) }

$origem = $null
foreach ($d in (Get-PSDrive -PSProvider FileSystem)) {
  foreach ($nome in @('Meu Drive', 'My Drive')) {
    $p = Join-Path $d.Root (Join-Path $nome 'M19_VISTORIAS_REDE')
    if (Test-Path -LiteralPath $p) { $origem = $p; break }
  }
  if ($origem) { break }
}
if (-not $origem) { Registra 'ERRO: pasta M19_VISTORIAS_REDE nao encontrada no Google Drive (o Drive para computador esta aberto e conectado a conta da Defesa Civil?)'; exit 1 }
if (-not (Test-Path -LiteralPath $destino)) { Registra ('ERRO: pasta da rede indisponivel: ' + $destino); exit 2 }

# Mantem o log pequeno
if ((Test-Path $log) -and ((Get-Item $log).Length -gt 2MB)) { Move-Item $log ($log + '.antigo') -Force }

robocopy $origem $destino /E /XO /R:2 /W:5 /NP /NDL /NJH /XF desktop.ini *.tmp ~* /LOG+:$log | Out-Null
$rc = $LASTEXITCODE
if ($rc -ge 8) { Registra ('ERRO na copia (robocopy ' + $rc + ')') } else { Registra ('Copia concluida (robocopy ' + $rc + ') de ' + $origem) }
exit 0
