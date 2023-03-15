@echo off

dotnet.exe publish ExcelReader.csproj --self-contained -o C:\IVI\Apps\Scripts\General\ExcelReader -c Release -r win-x64 ^
/p:PublishTrimmed=true /p:TrimMode=Link /p:PublishSingleFile=true /p:IncludeNativeLibrariesForSelfExtract=true
