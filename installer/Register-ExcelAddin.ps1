param(
    [Parameter(Mandatory = $true)]
    [string]$AddinSourcePath
)

$targetDir = Join-Path $env:APPDATA "Microsoft\AddIns"
$targetPath = Join-Path $targetDir "BulkSms.xlam"

New-Item -Path $targetDir -ItemType Directory -Force | Out-Null
Copy-Item -Path $AddinSourcePath -Destination $targetPath -Force

$excelOptions = "HKCU:\Software\Microsoft\Office\16.0\Excel\Options"
New-Item -Path $excelOptions -Force | Out-Null

$existing = Get-ItemProperty -Path $excelOptions -ErrorAction SilentlyContinue
$openKeys = @()

if ($existing) {
    $existing.PSObject.Properties |
        Where-Object { $_.Name -like "OPEN*" } |
        Sort-Object Name |
        ForEach-Object { $openKeys += $_.Name }
}

$matchingKey = $null
foreach ($key in $openKeys) {
    if ((Get-ItemPropertyValue -Path $excelOptions -Name $key) -eq "`"$targetPath`"") {
        $matchingKey = $key
        break
    }
}

if (-not $matchingKey) {
    $nextIndex = if ($openKeys.Count -eq 0) { "" } else { $openKeys.Count }
    New-ItemProperty -Path $excelOptions -Name ("OPEN" + $nextIndex) -Value "`"$targetPath`"" -PropertyType String -Force | Out-Null
}

Write-Host "Registered Excel add-in at $targetPath"
