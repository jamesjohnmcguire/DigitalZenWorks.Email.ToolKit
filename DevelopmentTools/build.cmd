@ECHO OFF
SETLOCAL
SET "message="

PUSHD "%~dp0.."
IF ERRORLEVEL 1 EXIT /B 1

IF /I "%~1"=="release" GOTO prepare
IF /I "%~1"=="publish" GOTO prepare

msbuild -restore -target:Rebuild SourceCode\DigitalZenWorks.Email.ToolKit.slnx
GOTO end

:prepare
SET "application=SourceCode\ToolKit.Application\ToolKit.Application.csproj"
SET "library=SourceCode\ToolKit.Library\ToolKit.Library.csproj"
SET "artifacts=%CD%\artifacts"
SET "branch="
SET "commit="
SET "dirty="
SET "version="
SET "libraryVersion="

FOR /F "delims=" %%V IN ('git branch --show-current') DO SET "branch=%%V"
IF NOT "%branch%"=="main" SET "message=Release and publish require the main branch."
IF DEFINED message GOTO end

FOR /F "delims=" %%V IN ('git status --porcelain') DO SET "dirty=1"
IF DEFINED dirty SET "message=Commit your changes before releasing or publishing."
IF DEFINED message GOTO end

FOR /F "delims=" %%V IN ('git rev-parse HEAD') DO SET "commit=%%V"
IF NOT DEFINED commit SET "message=Unable to read the current Git commit."
IF DEFINED message GOTO end

FOR /F "delims=" %%V IN ('dotnet msbuild -nologo -getProperty:Version -p:Configuration=Release %application%') DO SET "version=%%V"

FOR /F "delims=" %%V IN ('dotnet msbuild -nologo -getProperty:Version -p:Configuration=Release %library%') DO SET "libraryVersion=%%V"

IF NOT DEFINED version SET "message=Unable to read the application version."
IF DEFINED message GOTO end

IF NOT DEFINED libraryVersion SET "message=Unable to read the library version."
IF DEFINED message GOTO end

IF NOT "%version%"=="%libraryVersion%" SET "message=Application and library versions do not match."
IF DEFINED message GOTO end

SET "tag=v%version%"

IF /I "%~1"=="release" GOTO release

:publish
SET "publishDirectory=%artifacts%\publish"
SET "package=%publishDirectory%\DigitalZenWorks.Email.ToolKit.%version%.nupkg"

msbuild "-property:Configuration=Release;GeneratePackageOnBuild=false;PackageOutputPath=%publishDirectory%" -restore -target:Rebuild;Pack "%library%"

IF ERRORLEVEL 1 GOTO end
IF NOT EXIST "%package%" SET "message=The NuGet package was not produced."
IF DEFINED message GOTO end
gh release upload "%tag%" "%package%" --clobber
IF ERRORLEVEL 1 GOTO end
gh workflow run build.yml --ref main -f version="%version%"
GOTO end

:release
SET "releaseDirectory=%artifacts%\release"
SET "archive=%releaseDirectory%\DigitalZenWorks.Email.ToolKit.zip"

msbuild "-property:Configuration=Release;DebugType=embedded;GeneratePackageOnBuild=false;PublishDir=%releaseDirectory%/;PublishDocumentationFiles=false;IncludeNativeLibrariesForSelfExtract=true;PublishReadyToRun=true;PublishSingleFile=true;RuntimeIdentifier=win-x64;SelfContained=true" -restore -target:Rebuild;Publish "%application%"

IF ERRORLEVEL 1 GOTO end
IF NOT EXIST "%releaseDirectory%\Det.exe" SET "message=Det.exe was not produced."
IF DEFINED message GOTO end
IF EXIST "%archive%" DEL /Q "%archive%"
IF EXIST "%archive%" SET "message=Unable to remove the old ZIP archive."
IF DEFINED message GOTO end

zip.exe -j "%archive%" "%releaseDirectory%\Det.exe"
IF ERRORLEVEL 1 GOTO end

gh release create "%tag%" "%archive%" --target "%commit%" --notes-file Documentation\ReleaseNotes.txt

:end
SET "buildResult=%ERRORLEVEL%"
IF DEFINED message ECHO %message% 1>&2
IF DEFINED message SET "buildResult=1"

POPD
EXIT /B %buildResult%
