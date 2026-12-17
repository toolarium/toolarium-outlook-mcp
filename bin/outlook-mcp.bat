@ECHO OFF

:::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::::
::
:: outlook-mcp.bat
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

setlocal
:: Take node from toolarium common-build if it is not in the path. Its output must not
:: reach stdout, which belongs to the protocol in server mode.
where node >nul 2>nul
if errorlevel 1 call cb --setenv >nul 2>nul

where node >nul 2>nul
if errorlevel 1 (
	echo .: ERROR: Node.js 20 or newer is required, e.g. by running: cb --setenv>&2
	exit /b 1
)
if not exist "%~dp0..\node_modules" (
	echo .: ERROR: Dependencies are missing. Please run npm install in the project folder.>&2
	exit /b 1
)

node "%~dp0..\src\index.js" %*
exit /b %ERRORLEVEL%
