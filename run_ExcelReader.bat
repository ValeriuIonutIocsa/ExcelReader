@echo off

C:\IVI\Apps\Scripts\General\ExcelReader\ExcelReader.exe ^
--mode=read ^
--excel_file_path=D:\\casdev\\td5\\0g\\t3\\999\\io_cnf_newGTM_FrqIn_FrqOut.xlsm ^
--parts_to_read=text,comments,formulas ^
--output_xml_file_path=D:\\tmp\\ExcelReader\\out.xml
