# FGTS Calamidade - Copia dos pedidos do Google Drive para a pasta da rede da Defesa Civil
# Origem : pasta FGTS_CALAMIDADE_2026 no "Meu Drive" (Google Drive para computador, conta da Defesa Civil)
# Destino: \\srv-dfs-01\SESMob\DefesaCivil\FGTS_CALAMIDADE  (unidade S: neste PC)
# Roda a cada 15 minutos pela tarefa agendada "FGTS - Copia pedidos para a rede".
# Copia so arquivos novos ou mais recentes e nunca apaga nada no servidor.
# Nao copia 99_Envios_em_andamento (arquivos temporarios) nem os atalhos do Google (.gdoc/.gsheet):
# a planilha vai em Excel, pela pasta 06_Planilha_Excel, atualizada a cada hora pelo sistema.
$destinos = @('\\srv-dfs-01\SESMob\DefesaCivil\FGTS_CALAMIDADE', 'S:\DefesaCivil\FGTS_CALAMIDADE')
$pastaScript = Split-Path -Parent $MyInvocation.MyCommand.Path
$log = Join-Path $pastaScript 'fgts_copia_rede.log'
function Registra($t) { Add-Content -Path $log -Value ((Get-Date -Format 'dd/MM/yyyy HH:mm:ss') + '  ' + $t) }
if ((Test-Path $log) -and ((Get-Item $log).Length -gt 2MB)) { Move-Item $log ($log + '.antigo') -Force }

$origem = $null
foreach ($d in (Get-PSDrive -PSProvider FileSystem)) {
  foreach ($nome in @('Meu Drive', 'My Drive')) {
    $p = Join-Path $d.Root (Join-Path $nome 'FGTS_CALAMIDADE_2026')
    if (Test-Path -LiteralPath $p) { $origem = $p; break }
  }
  if ($origem) { break }
}
if (-not $origem) { Registra 'ERRO: pasta FGTS_CALAMIDADE_2026 nao encontrada no Google Drive (o Drive para computador esta aberto e conectado a conta da Defesa Civil?)'; exit 1 }

$destino = $null
foreach ($d in $destinos) {
  $pai = Split-Path -Parent $d
  if (Test-Path -LiteralPath $pai) { $destino = $d; break }
}
if (-not $destino) { Registra ('ERRO: pasta da rede indisponivel: ' + ($destinos -join ' / ')); exit 2 }
if (-not (Test-Path -LiteralPath $destino)) { New-Item -ItemType Directory -Path $destino -Force | Out-Null; Registra ('Pasta criada na rede: ' + $destino) }

$opc = @('/E', '/XO', '/R:2', '/W:5', '/NP', '/NDL', '/NJH', ('/LOG+:' + $log))
$xf = @('desktop.ini', '*.tmp', '~*', '*.gdoc', '*.gsheet', '*.gslides')
$pior = 0
foreach ($sub in @('01_Pedidos', '02_Provas', '03_Declaracoes_Emitidas', '04_Indeferidos', '05_Lista_Caixa', '06_Planilha_Excel')) {
  $o = Join-Path $origem $sub; $d = Join-Path $destino $sub
  if (-not (Test-Path -LiteralPath $o)) { continue }
  robocopy $o $d @opc /XF @xf | Out-Null
  if ($LASTEXITCODE -gt $pior) { $pior = $LASTEXITCODE }
}
if ($pior -ge 8) { Registra ('ERRO na copia (robocopy ' + $pior + ')') } else { Registra ('Copia concluida para ' + $destino + ' (robocopy ' + $pior + ')') }
exit 0
