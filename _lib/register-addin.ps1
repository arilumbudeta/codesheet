# Daftarkan manifest CodeSheet sebagai developer add-in Excel (per user, HKCU).
# Dipanggil oleh repair_addin.bat (manual) dan run_server_hidden.vbs (self-heal tiap login).
param([switch]$Quiet)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$manifest = Join-Path $root 'addin\manifest.xml'

if (-not (Test-Path $manifest)) {
  if (-not $Quiet) { Write-Host "[CodeSheet] manifest tidak ada: $manifest" }
  exit 1
}

$xml = Get-Content -Raw -Path $manifest
$match = [regex]::Match($xml, '<Id>\s*([0-9a-fA-F\-]{36})\s*</Id>')
if (-not $match.Success) {
  if (-not $Quiet) { Write-Host '[CodeSheet] <Id> tidak ditemukan di manifest' }
  exit 1
}
$id = $match.Groups[1].Value

$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }

# buang entri lama yang menunjuk manifest yang sama tapi nama key-nya beda
$existing = Get-ItemProperty -Path $key
$removed = @()
foreach ($prop in $existing.PSObject.Properties) {
  if ($prop.Name -like 'PS*') { continue }
  if ($prop.Name -ne $id -and ([string]$prop.Value).Trim() -eq $manifest) {
    Remove-ItemProperty -Path $key -Name $prop.Name -ErrorAction SilentlyContinue
    $removed += $prop.Name
  }
}

New-ItemProperty -Path $key -Name $id -Value $manifest -PropertyType String -Force | Out-Null

if (-not $Quiet) {
  Write-Host "[CodeSheet] id       : $id"
  Write-Host "[CodeSheet] manifest : $manifest"
  if ($removed.Count) { Write-Host "[CodeSheet] entri lama dibuang: $($removed -join ', ')" }
  if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Write-Host '[CodeSheet] Excel sedang jalan - simpan kerjaan, tutup SEMUA jendela Excel, lalu buka lagi.'
  } else {
    Write-Host '[CodeSheet] buka Excel, grup CodeSheet muncul di tab Home.'
  }
}

exit 0
