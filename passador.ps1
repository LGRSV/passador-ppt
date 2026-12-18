# Passador de slides - roda no PC da apresentação (sem instalar nada). Lê os comandos do celular e controla o PowerPoint.
# Uso: powershell -ExecutionPolicy Bypass -File passador.ps1     (Ctrl+C para parar)
$TOPIC = "passador-8890e538bbc7"; $R = "https://ntfy.sh/"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$since = [int][double]::Parse((Get-Date -UFormat %s))
function PP { try { [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { $null } }
function Status($txt) { try { Invoke-RestMethod -Method Post -Uri ($R + $TOPIC + "-status") -Body $txt | Out-Null } catch {} }
$ultimo = (Get-Date).AddMinutes(-1)
Write-Host "Passador ligado. Abra o PowerPoint com a apresentação. Ctrl+C para sair."
while ($true) {
  try {
    $msgs = Invoke-RestMethod -Uri ($R + $TOPIC + "/json?poll=1&since=$since") -TimeoutSec 20
  } catch { Start-Sleep 2; continue }
  $lista = if ($msgs -is [string]) { $msgs -split "`n" | Where-Object { $_.Trim() } | ForEach-Object { $_ | ConvertFrom-Json } } else { @($msgs) }
  foreach ($o in $lista) {
    if (-not $o) { continue }
    if ($o.event -ne 'message') { continue }
    $since = $o.id; $c = "$($o.message)"
    $pp = PP; if (-not $pp) { Write-Host "PowerPoint não está aberto"; continue }
    try {
      if ($c -eq 'start') { $pp.ActivePresentation.SlideShowSettings.Run() | Out-Null }
      elseif ($pp.SlideShowWindows.Count -eq 0) { $pp.ActivePresentation.SlideShowSettings.Run() | Out-Null }
      $v = $pp.SlideShowWindows.Item(1).View
      switch -regex ($c) {
        '^next$'  { $v.Next() }
        '^prev$'  { $v.Previous() }
        '^first$' { $v.First() }
        '^last$'  { $v.Last() }
        '^black$' { if ($v.State -eq 3) { $v.State = 1 } else { $v.State = 3 } }
        '^end$'   { $v.Exit() }
        '^goto:(\d+)$' { $v.GotoSlide([int]$Matches[1]) }
      }
      Start-Sleep -Milliseconds 150
      if ($pp.SlideShowWindows.Count -gt 0) { $n = $pp.SlideShowWindows.Item(1).View.CurrentShowPosition; $t = $pp.ActivePresentation.Slides.Count; Status "Slide $n de $t" } else { Status "Apresentação encerrada" }
      Write-Host "$(Get-Date -f HH:mm:ss) $c"
    } catch { Write-Host "erro: $_" }
  }
  # sinal de vida a cada ~20 s: o celular mostra o slide atual mesmo sem apertar nada
  if (((Get-Date) - $ultimo).TotalSeconds -gt 20) {
    $ultimo = Get-Date; $pp = PP
    if ($pp -and $pp.SlideShowWindows.Count -gt 0) { Status ("Slide " + $pp.SlideShowWindows.Item(1).View.CurrentShowPosition + " de " + $pp.ActivePresentation.Slides.Count) } else { Status "PC ligado, sem apresentação" }
  }
  Start-Sleep -Milliseconds 400
}
