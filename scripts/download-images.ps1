function ConvertFrom-URL-Name  {
    param (
        [string]$url
    )
    $segments = $url -split "/"
    Write-Output $segments[-1]
}

function Get-ImageFromURL {
    param (
        [string]$url
    )
    $name = ConvertFrom-URL-Name $url
    $response = Invoke-WebRequest `
        -Uri $url `
        -OutFile $name `
        -Headers @{
          'User-Agent' = 'Tarot-Downloader/0.1 (contact: tgf6673140@outlook.com)'
        }
    Write-Host "response = ", $response
}

function Read-URLList {
    param(
        [string]$path
    )
    $lines = Get-Content -Path $path -Delimiter "\n"
    Write-Output $lines
}

function Get-Images {
    param(
        [string]$path
    )
    $lines = Read-URLList $path
    foreach($line in $lines) {
        Start-Sleep -Milliseconds 6000
        Get-ImageFromURL $line
    }
}