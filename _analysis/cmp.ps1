Set-Location $PSScriptRoot
$out = @()
foreach ($f in Get-ChildItem vba-realpage-c) {
  $b = Join-Path vba-c $f.Name
  if (Test-Path $b) {
    $same = (Get-FileHash $b).Hash -eq (Get-FileHash $f.FullName).Hash
    $out += "$($f.Name) same=$same"
  } else { $out += "$($f.Name) MISSING in boston" }
}
$out | Where-Object { $_ -notmatch 'Sheet\d+\.cls' }
"--- boston files"
(Get-ChildItem vba-c).Name | Where-Object { $_ -match 'Aff|Unit' }
