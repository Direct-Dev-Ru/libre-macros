[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$Path,
    [string]$OfficePath
)

$ErrorActionPreference = 'Stop'
$file = (Resolve-Path -LiteralPath $Path).Path
$extension = [System.IO.Path]::GetExtension($file).ToLowerInvariant()
$allowedExtensions = @('.ods', '.odt', '.odp', '.ots', '.ott', '.otp')
if ($extension -notin $allowedExtensions) {
    throw "Ожидается ODF-файл (.ods/.odt/.odp/.ots/.ott/.otp), получен: $extension. Отдельный .py этим способом не подписывается."
}

if (-not $OfficePath) {
    $officeCommand = Get-Command aoffice.exe, alteroffice.exe, soffice.exe, libreoffice.exe -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if (-not $officeCommand) {
        throw 'Офисное приложение не найдено. Передайте путь через -OfficePath.'
    }
    $OfficePath = $officeCommand.Source
}

Write-Host "Открываю $file в $OfficePath. Выполните подписание в интерфейсе; автоматически файл не подписывается."
$quotedFile = '"{0}"' -f $file
Start-Process -FilePath $OfficePath -ArgumentList $quotedFile
