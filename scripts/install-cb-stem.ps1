[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = "Stop"
$fontSource = (Resolve-Path (Join-Path $PSScriptRoot "..\assets\fonts\CB_Stem\CB_Stem.05ttf")).Path
$fontDestination = Join-Path $env:LOCALAPPDATA "Microsoft\Windows\Fonts"
$registryPath = "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts"

New-Item -ItemType Directory -Force -Path $fontDestination | Out-Null
New-Item -Path $registryPath -Force | Out-Null

Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class FontInstallerNative {
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    public static extern int AddFontResourceW(string fileName);
}
"@

$installed = @()
foreach ($font in Get-ChildItem -LiteralPath $fontSource -Filter "*.ttf") {
    $target = Join-Path $fontDestination $font.Name
    if ($PSCmdlet.ShouldProcess($target, "Install CB Stem font for the current Windows user")) {
        Copy-Item -LiteralPath $font.FullName -Destination $target -Force
        $displayName = "{0} (TrueType)" -f $font.BaseName.Replace("-", " ")
        New-ItemProperty -Path $registryPath -Name $displayName -Value $font.Name -PropertyType String -Force | Out-Null
        [void][FontInstallerNative]::AddFontResourceW($target)
        $installed += $font.Name
    }
}

Write-Host ("Installed for the current user: {0}" -f ($installed -join ", "))
Write-Host "Restart PowerPoint and the agent host before editing presentations."
