@ECHO OFF

:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
::
:: install.bat
::
:: Copyright by toolarium, all rights reserved.
::
:: This file is part of the toolarium outlook-mcp.
::
:: The outlook-mcp is free software: you can redistribute it and/or modify
:: it under the terms of the GNU General Public License as published by
:: the Free Software Foundation, either version 3 of the License, or
:: (at your option) any later version.
::
:: The outlook-mcp is distributed in the hope that it will be useful,
:: but WITHOUT ANY WARRANTY; without even the implied warranty of
:: MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
:: GNU General Public License for more details.
::
:: You should have received a copy of the GNU General Public License
:: along with toolarium-outlook-mcp. If not, see <http://www.gnu.org/licenses/>.
::
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::

:: Install from a checkout:    bin\install.bat [OPTION]...
:: Install without a checkout: powershell -c "irm https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.ps1 | iex"
:: (install.ps1 saves this file to %TEMP% and runs it: cmd cannot run a batch file from a pipe)

setlocal
:: before shift, which also moves %0
set "SCRIPT_PATH=%~dp0"
set "ARCHIVE_URL=https://github.com/toolarium/toolarium-outlook-mcp/archive/refs/heads/master.tar.gz"
if defined OUTLOOK_MCP_ARCHIVE_URL set "ARCHIVE_URL=%OUTLOOK_MCP_ARCHIVE_URL%"
set "SERVER_ARGS=serve --allow-drafts"
set "LOGIN=true"
set "REGISTER=true"


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:CHECK_PARAMETER
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
if "%~1"=="" goto CHECK_NODE
if "%~1"=="-h" goto HELP
if "%~1"=="--help" goto HELP
if "%~1"=="--read-only" set "SERVER_ARGS=serve" & shift & goto CHECK_PARAMETER
if "%~1"=="--no-login" set "LOGIN=false" & shift & goto CHECK_PARAMETER
if "%~1"=="--no-register" set "REGISTER=false" & shift & goto CHECK_PARAMETER
echo .: ERROR: Unknown option %~1, see --help.>&2
exit /b 1


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:HELP
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
echo install.bat - Installs the Outlook MCP server. Can be repeated, e.g. after an update.
echo.
echo Started from a checkout, it installs that folder. Otherwise it downloads the project to
echo %LOCALAPPDATA%\toolarium-outlook-mcp\app, or to OUTLOOK_MCP_HOME if set.
echo OUTLOOK_MCP_ARCHIVE_URL selects another archive, e.g. of a tag.
echo.
echo Overview of the available OPTIONs:
echo  -h, --help           Show this help message.
echo  --read-only          The assistant can only read, not prepare mails or calendar entries.
echo  --no-login           Do not sign in to Outlook.
echo  --no-register        Do not register the server with "claude mcp add", e.g. for another MCP client.
exit /b 0


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:CHECK_NODE
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:: Take node from toolarium common-build if it is not in the path
where node >nul 2>nul
if errorlevel 1 call cb --setenv >nul 2>nul
node -e "process.exit(parseInt(process.versions.node, 10) < 20 ? 1 : 0)" >nul 2>nul
if errorlevel 1 (
	echo .: ERROR: Node.js 20 or newer is required, see https://nodejs.org or run: cb --setenv>&2
	exit /b 1
)
if exist "%SCRIPT_PATH%..\src\index.js" (
	for %%i in ("%SCRIPT_PATH%..") do set "PROJECT_PATH=%%~fi"
	goto INSTALL
)
set "PROJECT_PATH=%OUTLOOK_MCP_HOME%"
if not defined PROJECT_PATH set "PROJECT_PATH=%LOCALAPPDATA%\toolarium-outlook-mcp\app"


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:DOWNLOAD
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:: Replaces an earlier download, never another folder
where curl >nul 2>nul && where tar >nul 2>nul
if errorlevel 1 (
	echo .: ERROR: curl and tar are required to download the project, they come with Windows 10 and newer.>&2
	exit /b 1
)
if exist "%PROJECT_PATH%" (
	findstr /c:"\"name\": \"toolarium-outlook-mcp\"" "%PROJECT_PATH%\package.json" >nul 2>nul
	if errorlevel 1 (
		echo .: ERROR: %PROJECT_PATH% exists and is not toolarium-outlook-mcp. Remove it or set OUTLOOK_MCP_HOME to another folder.>&2
		exit /b 1
	)
)
echo .: Download toolarium-outlook-mcp to %PROJECT_PATH%...
set "DOWNLOAD_PATH=%PROJECT_PATH%.download"
if exist "%DOWNLOAD_PATH%" rmdir /s /q "%DOWNLOAD_PATH%"
mkdir "%DOWNLOAD_PATH%" || exit /b 1
curl -fsSL -o "%DOWNLOAD_PATH%\project.tar.gz" "%ARCHIVE_URL%" && tar -xzf "%DOWNLOAD_PATH%\project.tar.gz" -C "%DOWNLOAD_PATH%" --strip-components=1
if errorlevel 1 (
	rmdir /s /q "%DOWNLOAD_PATH%"
	echo .: ERROR: The download from %ARCHIVE_URL% failed.>&2
	exit /b 1
)
del "%DOWNLOAD_PATH%\project.tar.gz"
if exist "%PROJECT_PATH%" rmdir /s /q "%PROJECT_PATH%"
if exist "%PROJECT_PATH%" (
	echo .: ERROR: %PROJECT_PATH% could not be replaced. Quit your MCP client and try again.>&2
	exit /b 1
)
move "%DOWNLOAD_PATH%" "%PROJECT_PATH%" >nul || exit /b 1


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:INSTALL
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
set "SERVER=%PROJECT_PATH%\bin\outlook-mcp.bat"
echo .: Install dependencies...
pushd "%PROJECT_PATH%"
call npm ci --no-fund --no-audit
if errorlevel 1 (
	popd
	echo .: ERROR: The dependencies could not be installed.>&2
	exit /b 1
)
popd

if "%LOGIN%"=="false" goto REGISTER
echo .: Sign in to Outlook...
call "%SERVER%" login
if errorlevel 1 echo .: WARNING: Not signed in. Repeat it with: "%SERVER%" login>&2


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:REGISTER
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
if "%REGISTER%"=="false" goto DONE
where claude >nul 2>nul
if errorlevel 1 (
	echo .: ERROR: The command claude was not found. Install it and run: "%PROJECT_PATH%\bin\install.bat" --no-login, or use --no-register for another MCP client.>&2
	exit /b 1
)
echo .: Register the server with claude mcp add...
call claude mcp get outlook >nul 2>nul
if errorlevel 1 goto ADD
call claude mcp get outlook 2>nul | findstr /c:"outlook-mcp" >nul
if errorlevel 1 (
	echo .: ERROR: Another server named "outlook" is registered. Remove it first: claude mcp remove outlook>&2
	exit /b 1
)
call claude mcp remove outlook --scope user
if errorlevel 1 exit /b 1

:ADD
call claude mcp add outlook --scope user -- cmd /c "%SERVER%" %SERVER_ARGS%
if errorlevel 1 exit /b 1


:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
:DONE
:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
echo .: Done. Restart your MCP client and check that "outlook" is connected.
exit /b 0
