echo off

mkdir deploy

pushd deploy
copy ..\bin\Debug\netcoreapp3.1\DocumentFormat.OpenXml.dll
copy ..\bin\Debug\netcoreapp3.1\ExcelReader.dll
copy ..\bin\Debug\netcoreapp3.1\ExcelReader.exe
copy ..\bin\Debug\netcoreapp3.1\ExcelReader.runtimeconfig.json
copy ..\bin\Debug\netcoreapp3.1\System.IO.Packaging.dll
popd
