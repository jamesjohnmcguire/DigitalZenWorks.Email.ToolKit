@ECHO OFF
SETLOCAL

SET "toolkitBuildExitCode=0"
SET "toolkitAction=%~1"
SET "toolkitLibrary=SourceCode\ToolKit.Library\ToolKit.Library.csproj"
SET "toolkitApplication=SourceCode\ToolKit.Application\ToolKit.Application.csproj"
SET "toolkitRepository=jamesjohnmcguire/DigitalZenWorks.Email.ToolKit"

PUSHD "%~dp0.."
IF ERRORLEVEL 1 EXIT /B 1

IF /I "%~1"=="release" GOTO prepare
IF /I "%~1"=="publish" GOTO prepare

:default
CALL :require msbuild
IF ERRORLEVEL 1 GOTO end

msbuild -restore -target:rebuild SourceCode\DigitalZenWorks.Email.ToolKit.slnx
SET "toolkitBuildExitCode=%ERRORLEVEL%"
GOTO end

:prepare
ECHO Preparing
CALL :require dotnet
IF ERRORLEVEL 1 GOTO end
CALL :require gh
IF ERRORLEVEL 1 GOTO end
CALL :require msbuild
IF ERRORLEVEL 1 GOTO end

SET "artifacts=%CD%\artifacts"

SET "applicationVersion="
FOR /F "delims=" %%a IN ('dotnet msbuild -nologo -getProperty:Version "-p:Configuration=Release" SourceCode\ToolKit.Application') DO SET "applicationVersion=%%a"
IF NOT DEFINED applicationVersion SET "message=Unable to read the application version."
IF NOT DEFINED applicationVersion GOTO error

SET "libraryVersion="
FOR /F "delims=" %%a IN ('dotnet msbuild -nologo -getProperty:Version "-p:Configuration=Release" SourceCode\ToolKit.Library') DO SET "libraryVersion=%%a"
IF NOT DEFINED libraryVersion SET "message=Unable to read the library version."
IF NOT DEFINED libraryVersion GOTO error

IF NOT "%applicationVersion%"=="%libraryVersion%" SET "message=Application and library versions do not match."
IF NOT "%applicationVersion%"=="%libraryVersion%" GOTO error

IF /I "%~1"=="release" GOTO release

:publish
SET "publishDirectory=%artifacts%\publish"

msbuild "-property:Configuration=Release;GeneratePackageOnBuild=false;PackageOutputPath=%publishDirectory%" -restore -target:Rebuild,Pack SourceCode\ToolKit.Library
SET "toolkitBuildExitCode=%ERRORLEVEL%"
IF NOT "%toolkitBuildExitCode%"=="0" GOTO end

::gh workflow run build.yml --ref main -f version="%libraryVersion%"
ECHO Would have published
SET "toolkitBuildExitCode=%ERRORLEVEL%"
IF NOT "%toolkitBuildExitCode%"=="0" GOTO end

ECHO NuGet publication requested.
GOTO end

:release
CALL :require zip
IF ERRORLEVEL 1 GOTO end

SET "releaseDirectory=%artifacts%\release"

SET "commit="
FOR /F "delims=" %%C IN ('git rev-parse HEAD') DO SET "commit=%%C"
IF NOT DEFINED commit SET "message=Unable to read the current Git commit."
IF NOT DEFINED commit GOTO error

msbuild -property:Configuration=Release;DebugType=embedded;PublishDir=%releaseDirectory%/;PublishDocumentationFiles=false;IncludeNativeLibrariesForSelfExtract=true;PublishReadyToRun=true;PublishSingleFile=true;Runtimeidentifier=win-x64;SelfContained=true -restore -target:Rebuild;Publish SourceCode\ToolKit.Application

CD %releaseDirectory%

zip.exe DigitalZenWorks.Email.ToolKit.zip Det.exe

::gh release create v%version% --notes-file ..\..\Documentation\ReleaseNotes.txt --target "%commit%" DigitalZenWorks.Email.ToolKit.zip
SET "toolkitBuildExitCode=%ERRORLEVEL%"
EXIT /B %toolkitBuildExitCode%

ECHO Would have released...

GOTO end

:require
WHERE "%~1" >NUL 2>&1
SET "toolkitBuildExitCode=%ERRORLEVEL%"
IF "%toolkitBuildExitCode%"=="0" EXIT /B 0
ECHO %~1 is required. Using a Visual Studio Developer Command Prompt Is Recommended.
EXIT /B %toolkitBuildExitCode%

:error
ECHO %message%
SET "toolkitBuildExitCode=1"

:end
POPD
EXIT /B %toolkitBuildExitCode%
