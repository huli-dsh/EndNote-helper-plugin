param(
  [Parameter(Mandatory=$true)][string]$Docx,
  [Parameter(Mandatory=$true)][string]$ResultPath
)

$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$result = @{
  ok = $false
  error = ''
  fields = 0
  paragraphs = 0
  templates = @()
  return_value = ''
  leftovers_killed = @()
}
$word = $null
$doc = $null

try {
  if (-not (Test-Path -LiteralPath $Docx -PathType Leaf)) {
    throw "Input DOCX not found: $Docx"
  }
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  try { $word.DisplayAlerts = 0 } catch {}
  try { $word.AutomationSecurity = 1 } catch {}
  $doc = $word.Documents.Open($Docx, $false, $false)
  $templateNames = @($word.Templates | ForEach-Object { $_.Name })
  $result.templates = $templateNames
  if (-not ($templateNames | Where-Object { $_ -match 'EndNote' })) {
    throw 'The EndNote Cite While You Write template was not loaded in Word.'
  }
  $ret = $word.Run('ENFormatBibliography')
  $result.return_value = [string]$ret
  Start-Sleep -Seconds 2
  $doc.Save()
  $result.fields = $doc.Fields.Count
  $result.paragraphs = $doc.Paragraphs.Count
  $result.ok = $true
}
catch {
  $result.ok = $false
  $result.error = $_.Exception.Message
}
finally {
  if ($doc -ne $null) {
    try { $doc.Close(0) } catch {}
  }
  if ($word -ne $null) {
    try { $word.Quit() } catch {}
  }
  Start-Sleep -Milliseconds 600
  $killed = @()
  $after = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
  foreach ($p in $after) {
    try {
      $p.Kill()
      $killed += $p.Id
    }
    catch {}
  }
  $result.leftovers_killed = $killed
  try {
    [System.IO.File]::WriteAllText(
      $ResultPath,
      ($result | ConvertTo-Json -Depth 6),
      (New-Object System.Text.UTF8Encoding($true))
    )
  }
  catch {}
}

if ($result.ok) { exit 0 } else { exit 1 }
