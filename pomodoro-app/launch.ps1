<#
.SYNOPSIS
  Launch Pomodoro Timer in Edge app mode (chromeless, always-on-top)
#>
param([string]$HtmlPath = "pomodoro.html")

$fullPath = Join-Path $PSScriptRoot $HtmlPath
if (-not (Test-Path $fullPath)) {
  Write-Error "File not found: $fullPath"
  return
}

$url = "file:///$($fullPath -replace '\\', '/')"

$edgePaths = @(
  "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
  "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
)
$edge = $edgePaths | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $edge) {
  Write-Warning "Microsoft Edge not found. Opening in default browser instead."
  Start-Process $fullPath
  return
}

$proc = Start-Process -FilePath $edge -ArgumentList @(
  "--app=$url",
  "--window-size=400,520",
  "--disable-extensions",
  "--disable-sync"
) -PassThru

Start-Sleep -Seconds 2

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class Win32 {
  [DllImport("user32.dll")]
  public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
    int X, int Y, int cx, int cy, uint uFlags);
  [DllImport("user32.dll")]
  public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
  public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
  public const uint SWP_NOMOVE = 0x0002;
  public const uint SWP_NOSIZE = 0x0001;
  public const uint SWP_SHOWWINDOW = 0x0040;
}
"@

$hwnd = [Win32]::FindWindow($null, "番茄钟")
if ($hwnd -ne [IntPtr]::Zero) {
  [Win32]::SetWindowPos($hwnd, [Win32]::HWND_TOPMOST, 0, 0, 0, 0,
    [Win32]::SWP_NOMOVE -bor [Win32]::SWP_NOSIZE -bor [Win32]::SWP_SHOWWINDOW)
  Write-Host "Pomodoro Timer launched (always-on-top)"
} else {
  Write-Warning "Window not found for always-on-top. The timer is still running."
}
