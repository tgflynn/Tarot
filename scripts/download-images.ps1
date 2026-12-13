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
   
}