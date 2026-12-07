# M19 - Copia das vistorias do Google Drive para a pasta da rede da Defesa Civil
# Origem : pasta M19_VISTORIAS_REDE no "Meu Drive" (Google Drive para computador, conta da Defesa Civil)
# Destino: \\srv-dfs-01\SESMob\DefesaCivil\M19_VISTORIAS
# Roda a cada 15 minutos pela tarefa agendada "M19 - Copia vistorias para a rede".
# Copia so arquivos novos ou mais recentes.
# AUTOS ASSINADOS: quando houver em 06_Laudos_Assinados um PDF cujo nome tenha o protocolo
# (ex.: "M19-2026-0027 assinado.pdf"), o PDF e o Word sem assinatura desse protocolo sao
# apagados de 04_Laudos_PDF e 05_Laudos_Word e deixam de ser copiados. Fotos e ficha continuam.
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

if ((Test-Path $log) -and ((Get-Item $log).Length -gt 2MB)) { Move-Item $log ($log + '.antigo') -Force }

# 1) Protocolos com Auto assinado em 06_Laudos_Assinados
$assinados = @{}
$pastaAss = Join-Path $destino '06_Laudos_Assinados'
if (Test-Path -LiteralPath $pastaAss) {
  Get-ChildItem -LiteralPath $pastaAss -Recurse -File -Filter *.pdf -ErrorAction SilentlyContinue | ForEach-Object {
    $m = [regex]::Match($_.Name, 'M19[-_ ]?(\d{4})[-_ ]?(\d{1,4})', 'IgnoreCase')
    if ($m.Success -and $_.Length -gt 1024) { $assinados[('M19-' + $m.Groups[1].Value + '-' + $m.Groups[2].Value.PadLeft(4, '0'))] = $_.Name }
  }
}

# 2) Apaga da rede o PDF e o Word sem assinatura desses protocolos
foreach ($prot in $assinados.Keys) {
  foreach ($sub in @('04_Laudos_PDF', '05_Laudos_Word')) {
    $p = Join-Path $destino $sub
    if (-not (Test-Path -LiteralPath $p)) { continue }
    Get-ChildItem -LiteralPath $p -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Name.StartsWith($prot) } | ForEach-Object {
      try { Remove-Item -LiteralPath $_.FullName -Force; Registra ('Assinado (' + $assinados[$prot] + '): removido ' + $sub + '\' + $_.Name) }
      catch { Registra ('ERRO ao remover ' + $_.FullName + ': ' + $_.Exception.Message) }
    }
  }
}

# 3) Copia: 01, 02 e 03 completos; 04 e 05 sem os protocolos ja assinados
$excluir = @($assinados.Keys | ForEach-Object { $_ + '*' })
$opc = @('/E', '/XO', '/R:2', '/W:5', '/NP', '/NDL', '/NJH', ('/LOG+:' + $log))
$pior = 0
foreach ($sub in @('01_Sistema', '02_Vistorias', '03_Fotografias', '04_Laudos_PDF', '05_Laudos_Word')) {
  $o = Join-Path $origem $sub; $d = Join-Path $destino $sub
  if (-not (Test-Path -LiteralPath $o)) { continue }
  $xf = @('desktop.ini', '*.tmp', '~*')
  if ($sub -in @('04_Laudos_PDF', '05_Laudos_Word')) { $xf += $excluir }
  robocopy $o $d @opc /XF @xf | Out-Null
  if ($LASTEXITCODE -gt $pior) { $pior = $LASTEXITCODE }
}
if ($pior -ge 8) { Registra ('ERRO na copia (robocopy ' + $pior + ')') } else { Registra ('Copia concluida (robocopy ' + $pior + '); autos assinados: ' + $assinados.Count) }
exit 0
