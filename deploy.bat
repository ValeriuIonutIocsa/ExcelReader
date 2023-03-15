@echo off

dotnet.exe publish ExcelReader.csproj --no-self-contained ^
-o C:\IVI\Apps\Scripts\General\ExcelReader -c Release -r win-x64 /p:PublishSingleFile=true
