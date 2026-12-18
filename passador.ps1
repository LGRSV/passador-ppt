# Passador de slides - roda no PC da apresentação (sem instalar nada). Lê os comandos do celular e controla o PowerPoint.
# Uso: powershell -ExecutionPolicy Bypass -File passador.ps1     (Ctrl+C para parar)
# Uma conexão contínua com o relé (ntfy.sh): consultar toda hora estoura o limite grátis.
$TOPIC = "passador-8890e538bbc7"; $R = "https://ntfy.sh/"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$since = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
function PP { try { [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { $null } }
function Status($txt) { try { Invoke-RestMethod -Method Post -Uri ($R + $TOPIC + "-status") -Body $txt | Out-Null } catch {} }
function Posicao { $pp = PP; if ($pp -and $pp.SlideShowWindows.Count -gt 0) { "Slide " + $pp.SlideShowWindows.Item(1).View.CurrentShowPosition + " de " + $pp.ActivePresentation.Slides.Count } else { "PC ligado, sem apresentação" } }
function Executar($c) {
  $pp = PP; if (-not $pp) { Write-Host "PowerPoint não está aberto"; return }
  try {
    if ($c -eq 'start' -or $pp.SlideShowWindows.Count -eq 0) { $pp.ActivePresentation.SlideShowSettings.Run() | Out-Null }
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
    Status (Posicao)
    Write-Host "$(Get-Date -f HH:mm:ss) $c"
  } catch { Write-Host "erro: $_" }
}
Write-Host "Passador ligado. Ctrl+C para sair."
Status (Posicao)
while ($true) {
  try {
    $req = [Net.WebRequest]::Create($R + $TOPIC + "/json?since=$since"); $req.Timeout = -1; $req.ReadWriteTimeout = 120000
    $sr = New-Object IO.StreamReader($req.GetResponse().GetResponseStream())
    while (($l = $sr.ReadLine()) -ne $null) {
      if (-not $l.Trim()) { continue }
      $o = $l | ConvertFrom-Json
      if ($o.event -eq 'message') { $since = $o.id; Executar "$($o.message)" }
      elseif ($o.event -eq 'keepalive') { Status (Posicao) }   # ~a cada 45 s: o celular vê que o PC está ligado
    }
  } catch { Write-Host "reconectando: $($_.Exception.Message)"; Start-Sleep 10 }
}
