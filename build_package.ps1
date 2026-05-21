$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$venvPython = Join-Path $projectRoot '.venv\Scripts\python.exe'
$requirementsFile = Join-Path $projectRoot 'requirements.txt'
$appName = 'MailPrintTool'
$buildDir = Join-Path $projectRoot 'build'
$distDir = Join-Path $projectRoot 'dist'
$distAppDir = Join-Path $distDir $appName
$releaseRoot = Join-Path $projectRoot 'package'
$packageDir = Join-Path $releaseRoot $appName
$zipPath = Join-Path $releaseRoot ($appName + '.zip')
$appVersion = '1.0.0.0'
$appCompanyName = 'P-BASE'
$appProductName = 'Mail Print Tool'
$appFileDescription = 'Bulk envelope and postcard address printing tool'
$iconPath = Join-Path $buildDir ($appName + '.icon.ico')
$versionInfoPath = Join-Path $buildDir ($appName + '.version.txt')
$chou3ReferenceOverlayPath = Join-Path $projectRoot 'assets\chou3_reference_overlay.png'

function Invoke-NativeCommand {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath,
        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    & $FilePath @Arguments

    if ($LASTEXITCODE -ne 0) {
        throw "Command failed with exit code ${LASTEXITCODE}: $FilePath $($Arguments -join ' ')"
    }
}

function New-VersionInfoFile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    $versionParts = $appVersion.Split('.')
    if ($versionParts.Count -ne 4) {
        throw "appVersion must contain four numeric parts: $appVersion"
    }

    $content = @"
VSVersionInfo(
    ffi=FixedFileInfo(
        filevers=($($versionParts[0]), $($versionParts[1]), $($versionParts[2]), $($versionParts[3])),
        prodvers=($($versionParts[0]), $($versionParts[1]), $($versionParts[2]), $($versionParts[3])),
        mask=0x3f,
        flags=0x0,
        OS=0x40004,
        fileType=0x1,
        subtype=0x0,
        date=(0, 0)
    ),
    kids=[
        StringFileInfo([
            StringTable(
                '041104B0',
                [
                    StringStruct('CompanyName', '$appCompanyName'),
                    StringStruct('FileDescription', '$appFileDescription'),
                    StringStruct('FileVersion', '$appVersion'),
                    StringStruct('InternalName', '$appName'),
                    StringStruct('OriginalFilename', '$appName.exe'),
                    StringStruct('ProductName', '$appProductName'),
                    StringStruct('ProductVersion', '$appVersion')
                ]
            )
        ]),
        VarFileInfo([VarStruct('Translation', [1041, 1200])])
    ]
)
"@

    Set-Content -LiteralPath $OutputPath -Value $content -Encoding UTF8
}

function New-AppIcon {
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    Add-Type -AssemblyName System.Drawing

    $bitmap = New-Object System.Drawing.Bitmap 256, 256
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $stream = New-Object System.IO.MemoryStream

    try {
        $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $graphics.Clear([System.Drawing.Color]::Transparent)

        $backgroundBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 68, 92, 142))
        $panelBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
        $accentPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 68, 92, 142)), 10
        $accentPen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round

        try {
            $graphics.FillEllipse($backgroundBrush, 16, 16, 224, 224)
            $graphics.FillRectangle($panelBrush, 54, 86, 148, 96)
            $graphics.DrawLine($accentPen, 54, 86, 128, 148)
            $graphics.DrawLine($accentPen, 202, 86, 128, 148)
            $graphics.DrawLine($accentPen, 54, 182, 128, 126)
            $graphics.DrawLine($accentPen, 202, 182, 128, 126)
        }
        finally {
            $backgroundBrush.Dispose()
            $panelBrush.Dispose()
            $accentPen.Dispose()
        }

        $bitmap.Save($stream, [System.Drawing.Imaging.ImageFormat]::Png)
        $pngBytes = $stream.ToArray()

        $fileStream = [System.IO.File]::Open($OutputPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
        $writer = New-Object System.IO.BinaryWriter($fileStream)
        try {
            $writer.Write([UInt16]0)
            $writer.Write([UInt16]1)
            $writer.Write([UInt16]1)
            $writer.Write([byte]0)
            $writer.Write([byte]0)
            $writer.Write([byte]0)
            $writer.Write([byte]0)
            $writer.Write([UInt16]1)
            $writer.Write([UInt16]32)
            $writer.Write([UInt32]$pngBytes.Length)
            $writer.Write([UInt32]22)
            $writer.Write($pngBytes)
        }
        finally {
            $writer.Dispose()
            $fileStream.Dispose()
        }
    }
    finally {
        $stream.Dispose()
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

function Initialize-Venv {
    if (Test-Path $venvPython) {
        return
    }

    Write-Host 'Python virtual environment was not found. Creating one...'

    $bootstrap = Get-Command py -ErrorAction SilentlyContinue
    if ($bootstrap) {
        Invoke-NativeCommand -FilePath $bootstrap.Source -Arguments @('-3', '-m', 'venv', (Join-Path $projectRoot '.venv'))
    }
    else {
        $python = Get-Command python -ErrorAction SilentlyContinue
        if (-not $python) {
            throw 'Python was not found. Install Python 3, then run build_package.cmd again.'
        }

        Invoke-NativeCommand -FilePath $python.Source -Arguments @('-m', 'venv', (Join-Path $projectRoot '.venv'))
    }

    if (-not (Test-Path $venvPython)) {
        throw "Failed to create the Python virtual environment: $venvPython"
    }
}

Push-Location $projectRoot
try {
    if (-not (Test-Path $requirementsFile)) {
        throw "requirements.txt was not found: $requirementsFile"
    }

    Initialize-Venv

    Invoke-NativeCommand -FilePath $venvPython -Arguments @(
        '-m'
        'pip'
        'install'
        '--upgrade'
        'pip'
    )

    Invoke-NativeCommand -FilePath $venvPython -Arguments @(
        '-m'
        'pip'
        'install'
        '-r'
        $requirementsFile
        'pyinstaller'
    )

    foreach ($path in @($buildDir, $distAppDir, $packageDir, $zipPath)) {
        if (Test-Path $path) {
            Remove-Item $path -Recurse -Force
        }
    }

    New-Item -ItemType Directory -Path $buildDir -Force | Out-Null
    New-Item -ItemType Directory -Path $releaseRoot -Force | Out-Null

    New-VersionInfoFile -OutputPath $versionInfoPath
    New-AppIcon -OutputPath $iconPath

    if (-not (Test-Path $chou3ReferenceOverlayPath)) {
        throw "Reference overlay asset was not found: $chou3ReferenceOverlayPath"
    }

    Invoke-NativeCommand -FilePath $venvPython -Arguments @(
        '-m'
        'PyInstaller'
        '--noconfirm'
        '--clean'
        '--windowed'
        '--name'
        $appName
        '--icon'
        $iconPath
        '--version-file'
        $versionInfoPath
        '--add-data'
        "$chou3ReferenceOverlayPath;assets"
        'main.py'
    )

    if (-not (Test-Path $distAppDir)) {
        throw "PyInstaller output was not found: $distAppDir"
    }

    New-Item -ItemType Directory -Path $packageDir -Force | Out-Null
    Copy-Item (Join-Path $distAppDir '*') $packageDir -Recurse -Force

    foreach ($fileName in @(
        'sample_addresses.csv',
        'InstallMailPrintTool.cmd',
        'README.md',
        'README_DEPLOY.txt',
        'README_USER.txt'
    )) {
        $sourcePath = Join-Path $projectRoot $fileName
        if (Test-Path $sourcePath) {
            Copy-Item $sourcePath $packageDir -Force
        }
    }

    Write-Host ''
    Write-Host 'Package folder created:'
    Write-Host $packageDir

    try {
        Compress-Archive -LiteralPath $packageDir -DestinationPath $zipPath -Force
        Write-Host ''
        Write-Host 'Package ZIP created:'
        Write-Host $zipPath
    }
    catch {
        Write-Warning 'ZIP creation was skipped because a packaged file was temporarily locked. Distribute the package folder directly, or run build_package.cmd again later to create the ZIP.'
    }
}
finally {
    Pop-Location
}
