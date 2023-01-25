echo off

mkdir %~dp0\deploy

pushd %~dp0\deploy
copy %~dp0\bin\Debug\netcoreapp3.1\DocumentFormat.OpenXml.dll
copy %~dp0\bin\Debug\netcoreapp3.1\ExcelReader.dll
copy %~dp0\bin\Debug\netcoreapp3.1\ExcelReader.exe
copy %~dp0\bin\Debug\netcoreapp3.1\ExcelReader.runtimeconfig.json
copy %~dp0\bin\Debug\netcoreapp3.1\System.IO.Packaging.dll
popd
