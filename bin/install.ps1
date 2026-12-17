#########################################################################
#
# install.ps1
#
# Copyright by toolarium, all rights reserved.
#
# This file is part of the toolarium outlook-mcp.
#
# The outlook-mcp is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# The outlook-mcp is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with toolarium-outlook-mcp. If not, see <http://www.gnu.org/licenses/>.
#
#########################################################################


# Installs the Outlook MCP server on Windows in one line. It runs install.bat, which does
# the work: cmd cannot run a batch file from a pipe, so it is saved to %TEMP% first.
#
# Usage: powershell -c "irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex"
#        powershell -ExecutionPolicy Bypass -File bin\install.ps1 [OPTION]...   (in a checkout)
#
# Environment:
#   OUTLOOK_MCP_OPTIONS        options of install.bat, e.g. "--read-only"; see install.bat --help
#   OUTLOOK_MCP_INSTALLER_URL  another install.bat, e.g. of a tag
#   and the variables of install.bat, such as OUTLOOK_MCP_HOME
#
# The script does not call exit: started with "irm ... | iex" it runs in the
# PowerShell session of the user, which must stay open.

function Install-ToolariumOutlookMcp {
    param([string[]] $Options)
    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'

    if (-not $Options) {
        $Options = @("$env:OUTLOOK_MCP_OPTIONS" -split '\s+' | Where-Object { $_ })
    }
    foreach ($option in $Options) {
        # passed on to cmd, so only plain options
        if ($option -notmatch '^--?[a-z][a-z-]*$') {
            Write-Error ".: ERROR: Unknown option $option, see install.bat --help."
            return
        }
    }

    # In a checkout, install.bat installs that checkout
    $installer = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'install.bat' }
    if (-not $installer -or -not (Test-Path $installer)) {
        $url = $env:OUTLOOK_MCP_INSTALLER_URL
        if ([string]::IsNullOrWhiteSpace($url)) {
            $url = 'https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.bat'
        }
        $installer = Join-Path $env:TEMP 'outlook-mcp-install.bat'
        Write-Host ".: Download the installer..."
        try {
            $script = (Invoke-WebRequest -Uri $url -UseBasicParsing).Content
        } catch {
            Write-Error ".: ERROR: The download from $url failed: $($_.Exception.Message)"
            return
        }
        if ($script -is [byte[]]) { $script = [System.Text.Encoding]::ASCII.GetString($script) }
        # cmd needs CRLF line ends, and no byte order mark before "@ECHO OFF"
        [System.IO.File]::WriteAllText($installer, ($script -replace "`r?`n", "`r`n"), [System.Text.Encoding]::ASCII)
    }

    & cmd.exe /c "`"$installer`" $($Options -join ' ')"
    if ($LASTEXITCODE -ne 0) {
        Write-Host ".: The installation failed with exit code $LASTEXITCODE." -ForegroundColor Red
    }
}

Install-ToolariumOutlookMcp -Options $args
