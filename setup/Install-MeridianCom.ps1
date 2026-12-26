# ============================================================================
# Remez for Excel
# File: Install-MeridianCom.ps1
# Author: Angel Hernandez (me@angelhernandezm.com)
# Description:
# Sets up Meridian's COM interface for the workbook.
#
# License: MIT
# ============================================================================
#
# MIT License
#
# Copyright (c) 2026 Angel Hernandez
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.
# ============================================================================

<#
Builds Meridian 1.1.0's COM interface for 64-bit Excel, registers it, and saves the settings Remez needs.

    powershell -ExecutionPolicy Bypass -File setup\Install-MeridianCom.ps1

Run it from an ordinary PowerShell window. Windows asks for administrator approval once, to register the COM server.
The API key is typed here without being shown, and is saved only as an environment variable of your Windows account.

-Model    the AI model to use. Without it, the saved one stays, or claude-opus-5-6 the first time
-Source   a Meridian folder you already have, instead of downloading the version this was tested with
-NewKey   ask for the key again, to replace the saved one
#>
param(
    [string]$Model = "",
    [string]$Source = "",
    [switch]$NewKey
)

$ErrorActionPreference = "Stop"
$commit = "39640d612d14eb420b6f467072241ebbcf4a0026"     # tagged v1.1.0
$target = Join-Path $env:ProgramFiles "Meridian\com-x64"

<#
.SYNOPSIS
Shows the title of the next step.
.PARAMETER text
The title.
#>
function Step($text) { Write-Host ""; Write-Host $text -ForegroundColor Cyan }

<#
.SYNOPSIS
Saves an environment variable for your Windows account, and sets it in this window too.
.PARAMETER name
The variable's name.
.PARAMETER value
Its value.
#>
function Save-Setting($name, $value) {
    [Environment]::SetEnvironmentVariable($name, $value, "User")
    Set-Item "env:$name" $value
}

if (-not [Environment]::Is64BitProcess) { throw "Use the 64-bit PowerShell, not the one marked (x86)." }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw "Close every Excel window first, then run this again." }

Step "1. Looking for the .NET 10 SDK"
$sdks = @()
if (Get-Command dotnet -ErrorAction SilentlyContinue) { $sdks = @(dotnet --list-sdks) }
if (-not ($sdks -match "^10\.")) {
    throw "The .NET 10 SDK is missing. Run: winget install Microsoft.DotNet.SDK.10   Then open a new PowerShell window and run this again."
}

$work = Join-Path $env:TEMP ("meridian-" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory $work | Out-Null
try {
    if ($Source) {
        $Source = (Resolve-Path $Source).Path
    } else {
        Step "2. Downloading Meridian 1.1.0"
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = "SilentlyContinue"
        Invoke-WebRequest "https://github.com/angelhernandezm/meridian/archive/$commit.zip" -OutFile "$work\m.zip" -UseBasicParsing
        Expand-Archive "$work\m.zip" $work
        $Source = Join-Path $work "meridian-$commit"
    }

    Step "3. Building the 64-bit COM server"
    dotnet publish (Join-Path $Source "src\Meridian.Interop.Com") -r win-x64 --self-contained false -c Release -o "$work\out"
    if ($LASTEXITCODE -ne 0) { throw "The build failed. The messages above say why." }

    Step "4. Registering it. Windows will ask for approval"
    # Program Files, so that other programs can't swap the files that Excel loads.
    $admin = @"
`$ErrorActionPreference = 'Stop'
try {
    if (Test-Path '$target') { Remove-Item '$target' -Recurse -Force }
    New-Item -ItemType Directory '$target' -Force | Out-Null
    Copy-Item '$($work.Replace("'", "''"))\out\*' '$target' -Recurse
    `$r = Start-Process "`$env:windir\System32\regsvr32.exe" -ArgumentList '/s "$target\Meridian.Interop.Com.comhost.dll"' -Wait -PassThru
    exit `$r.ExitCode
} catch { exit 99 }
"@
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($admin))
    $shell = "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe"
    $p = Start-Process $shell -Verb RunAs -ArgumentList "-NoProfile -WindowStyle Hidden -EncodedCommand $encoded" -Wait -PassThru
    if ($p.ExitCode -eq 99) { throw "The files could not be copied to $target. Close any program that uses Meridian and try again." }
    if ($p.ExitCode -ne 0) { throw "regsvr32 failed with code $($p.ExitCode)." }
} finally {
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}

Step "5. Saving the settings"
$provider = [Environment]::GetEnvironmentVariable("MERIDIAN_DEFAULT_PROVIDER", "User")
if ($provider -and $provider -ne "Anthropic") {
    Write-Warning "MERIDIAN_DEFAULT_PROVIDER was $provider. It is now Anthropic, which also affects other programs that use Meridian through COM."
}
Save-Setting "MERIDIAN_DEFAULT_PROVIDER" "Anthropic"
if (-not $Model) { $Model = [Environment]::GetEnvironmentVariable("MERIDIAN_ANTHROPIC_CHAT_MODEL", "User") }
if (-not $Model) { $Model = "claude-opus-5-6" }
Save-Setting "MERIDIAN_ANTHROPIC_CHAT_MODEL" $Model
if (-not $env:MERIDIAN_TIMEOUT_SECONDS) { Save-Setting "MERIDIAN_TIMEOUT_SECONDS" "300" }    # long answers need more than the usual 100
if ($NewKey -or -not $env:MERIDIAN_ANTHROPIC_API_KEY) {
    $secure = Read-Host "Paste your Anthropic API key. It won't be shown" -AsSecureString
    $key = (New-Object Net.NetworkCredential("", $secure)).Password.Trim()
    if (-not $key) { throw "No key was entered. Run this again when you have one." }
    Save-Setting "MERIDIAN_ANTHROPIC_API_KEY" $key
}

Step "6. Checking that it starts"
# In a new Windows PowerShell, the same way Excel does it. Nothing is sent to the AI service.
& $shell -NoProfile -Command "try { `$a = New-Object -ComObject Meridian.AgentService; `$a.CloseSession(`$a.CreateSession('assistant')); exit 0 } catch { Write-Host `$_.Exception.Message; exit 1 }"
if ($LASTEXITCODE -ne 0) { throw "Meridian is registered but did not start. The message above says why." }

Write-Host ""
Write-Host "Ready. Open Remez.xlsm and ask a question." -ForegroundColor Green
