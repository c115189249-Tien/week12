# convert_images.ps1
$ErrorActionPreference = "Stop"

$imgDir = "c:\Users\GIA TIEN\Downloads\Project\week12-1\images"
$imgs = Get-ChildItem -Path $imgDir -Filter *.png
$dict = @{}

foreach ($img in $imgs) {
    $bytes = [System.IO.File]::ReadAllBytes($img.FullName)
    $b64 = [System.Convert]::ToBase64String($bytes)
    $dict[$img.Name] = "data:image/png;base64,$b64"
    Write-Host "Encoded: $($img.Name)"
}

$json = $dict | ConvertTo-Json -Compress
[System.IO.File]::WriteAllText("c:\Users\GIA TIEN\Downloads\Project\week12-1\images_base64.json", $json, [System.Text.Encoding]::UTF8)
Write-Host "Base64 JSON written successfully."
