using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Xml;
using ExcelReader.Cli;
using System.Diagnostics;

namespace ExcelReader
{
    public class ExcelReader
    {
        private ReadCommandLineArguments readCommandLineArguments;

        public ExcelReader(ReadCommandLineArguments readCommandLineArguments)
        {
            this.readCommandLineArguments = readCommandLineArguments;
        }

        public void Work()
        {
            try
            {
                Stopwatch stopwatch = Stopwatch.StartNew();

                string excelFilePathString = readCommandLineArguments.GetExcelFilePathString();
                Console.Out.WriteLine(
                    "reading Excel file:" + Environment.NewLine + excelFilePathString
                );

                string? outputXmlFilePathString =
                    readCommandLineArguments.GetOutputXmlFilePathString();
                Console.Out.WriteLine(
                    "generating XML file:" + Environment.NewLine + outputXmlFilePathString
                );

                FileInfo excelFileInfo = new FileInfo(excelFilePathString);
                if (!excelFileInfo.Exists)
                {
                    Console.Error.WriteLine("ERROR - the Excel file does not exist");
                    throw new Exception();
                }

                FileInfo outputXmlFileInfo = new FileInfo(outputXmlFilePathString);
                if (outputXmlFileInfo.Directory != null && !outputXmlFileInfo.Directory.Exists)
                {
                    outputXmlFileInfo.Directory.Create();
                }

                XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
                xmlWriterSettings.Indent = true;

                using (
                    Stream excelFileStream = new FileStream(excelFilePathString,
                        FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                )
                using (
                    SpreadsheetDocument spreadsheetDocument = SpreadsheetDocument.Open(excelFileStream, false)
                )
                using (
                    XmlWriter xmlWriter = XmlWriter.Create(outputXmlFilePathString, xmlWriterSettings)
                )
                {
                    xmlWriter.WriteStartDocument();

                    xmlWriter.WriteStartElement("ExcelFile");
                    xmlWriter.WriteAttributeString("Path", excelFilePathString);

                    WorkbookPart? workbookPart = spreadsheetDocument.WorkbookPart;
                    if (workbookPart != null)
                    {
                        if (workbookPart.Workbook.CalculationProperties != null)
                        {
                            workbookPart.Workbook.CalculationProperties.ForceFullCalculation = true;
                            workbookPart.Workbook.CalculationProperties.FullCalculationOnLoad = true;
                        }

                        Sheets? sheets = workbookPart.Workbook.Sheets;
                        if (sheets != null)
                        {
                            int sheetCount = sheets.ChildElements.Count;
                            for (int sheetIndex = 0; sheetIndex < sheetCount; sheetIndex++)
                            {
                                Sheet sheet = (Sheet)sheets.ChildElements.GetItem(sheetIndex);
                                ReadSheet(sheet, workbookPart, xmlWriter);
                            }
                        }
                    }
                    xmlWriter.WriteEndElement();
                    xmlWriter.WriteEndDocument();
                    xmlWriter.Close();
                }

                stopwatch.Stop();
                Console.Out.WriteLine("done, execution time " + stopwatch.Elapsed);
            }
            catch (Exception exc)
            {
                Console.Error.WriteLine("ERROR - failed to read the Excel file");
                Console.Error.WriteLine(exc);
            }
        }

        private void ReadSheet(Sheet sheet, WorkbookPart workbookPart, XmlWriter xmlWriter)
        {
            xmlWriter.WriteStartElement("Sheet");

            string? tmpSheetName = sheet.Name;
            string sheetName = tmpSheetName ?? "NULL";
            Console.Out.WriteLine("reading Excel sheet " + sheetName);
            xmlWriter.WriteAttributeString("Name", sheetName);

            WorksheetPart? worksheetPart = null;
            string? sheetId = sheet.Id;
            if (sheetId != null)
            {
                worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetId);
            }

            Dictionary<string, ExcelReaderCell> cellsByNameDictionary =
                new Dictionary<string, ExcelReaderCell>();
            if (worksheetPart != null)
            {
                HashSet<string> partsToReadHashSet =
                    readCommandLineArguments.GetPartsToReadHashSet();
                if (partsToReadHashSet.Contains("text"))
                {
                    Console.Out.WriteLine("reading text");
                    ReadText(sheetName, worksheetPart, workbookPart, cellsByNameDictionary);
                }

                if (partsToReadHashSet.Contains("formulas"))
                {
                    Console.Out.WriteLine("reading formulas");
                    ReadFormulas(sheetName, worksheetPart, workbookPart, cellsByNameDictionary);
                }

                if (partsToReadHashSet.Contains("comments"))
                {
                    Console.Out.WriteLine("reading comments");
                    ReadComments(sheetName, worksheetPart, workbookPart, cellsByNameDictionary);
                }
            }

            foreach (KeyValuePair<string, ExcelReaderCell> keyValue in cellsByNameDictionary)
            {
                string cellName = keyValue.Key;
                ExcelReaderCell? excelReaderCell = keyValue.Value;

                xmlWriter.WriteStartElement("Cell");
                xmlWriter.WriteAttributeString("Sheet", sheetName);
                xmlWriter.WriteAttributeString("Name", cellName);

                if (excelReaderCell != null)
                {
                    string? text = excelReaderCell.GetText();
                    if (text != null)
                    {
                        xmlWriter.WriteStartElement("Text");
                        xmlWriter.WriteCData(text);
                        xmlWriter.WriteEndElement();
                    }

                    string? formula = excelReaderCell.GetFormula();
                    if (formula != null)
                    {
                        xmlWriter.WriteStartElement("Formula");
                        xmlWriter.WriteCData(formula);
                        xmlWriter.WriteEndElement();
                    }

                    string? comment = excelReaderCell.GetComment();
                    if (comment != null)
                    {
                        xmlWriter.WriteStartElement("Comment");
                        xmlWriter.WriteCData(comment);
                        xmlWriter.WriteEndElement();
                    }
                }

                xmlWriter.WriteEndElement();
            }
            xmlWriter.WriteEndElement();
        }

        private static void ReadText(
            string? sheetName,
            WorksheetPart worksheetPart,
            WorkbookPart workbookPart,
            Dictionary<string, ExcelReaderCell> cellsByNameDictionary
        )
        {
            SheetData? sheetData = null;
            Worksheet worksheet = worksheetPart.Worksheet;
            for (int i = 0; i < worksheet.ChildElements.Count; i++)
            {
                Object obj = worksheet.ChildElements.GetItem(i);
                if (obj is SheetData)
                {
                    sheetData = (SheetData)obj;
                }
            }
            if (sheetData != null)
            {
                int rowCount = sheetData.ChildElements.Count;
                for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
                {
                    Row row = (Row)sheetData.ChildElements.GetItem(rowIndex);

                    int colCount = row.ChildElements.Count;
                    for (int colIndex = 0; colIndex < colCount; colIndex++)
                    {
                        Cell cell = (Cell)row.ChildElements.GetItem(colIndex);
                        string? cellName = cell.CellReference;

                        string cellTextString = ComputeCellTextString(cell, workbookPart);
                        if (!String.IsNullOrWhiteSpace(cellTextString))
                        {
                            ExcelReaderCell? excelReaderCell =
                                GetOrCreateExcelReaderCell(cellName, cellsByNameDictionary);
                            if (excelReaderCell != null)
                            {
                                excelReaderCell.SetText(cellTextString);
                            }
                        }
                    }
                }
            }
        }

        private static string ComputeCellTextString(Cell cell, WorkbookPart workbookPart)
        {
            string cellTextString = string.Empty;
            if (cell.DataType == null)
            {
                if (cell.CellValue != null && cell.CellValue.Text != null)
                {
                    cellTextString = cell.CellValue.Text;
                }
            }
            else if (
                cell.DataType == CellValues.String
                || cell.DataType == CellValues.InlineString
                || cell.DataType == CellValues.Number
                || cell.DataType == CellValues.Boolean
                || cell.DataType == CellValues.Date
                || cell.DataType == CellValues.Error
            )
            {
                if (cell.InnerText != null)
                {
                    cellTextString = cell.InnerText;
                }
                else
                {
                    if (cell.CellValue != null && cell.CellValue.Text != null)
                    {
                        cellTextString = cell.CellValue.Text;
                    }
                }
            }
            else if (cell.DataType == CellValues.SharedString)
            {
                int id = -1;
                if (Int32.TryParse(cell.InnerText, out id))
                {
                    SharedStringTablePart? sharedStringTablePart =
                        workbookPart.SharedStringTablePart;
                    if (sharedStringTablePart != null)
                    {
                        SharedStringItem? item = sharedStringTablePart.SharedStringTable
                            .Elements<SharedStringItem>()
                            .ElementAt(id);
                        if (item != null)
                        {
                            if (item.Text != null)
                            {
                                cellTextString = item.Text.Text;
                            }
                            else if (item.InnerText != null)
                            {
                                cellTextString = item.InnerText;
                            }
                            else if (item.InnerXml != null)
                            {
                                cellTextString = item.InnerXml;
                            }
                        }
                    }
                }
            }
            return cellTextString;
        }

        private void ReadFormulas(
            string? sheetName,
            WorksheetPart worksheetPart,
            WorkbookPart workbookPart,
            Dictionary<string, ExcelReaderCell> cellsByNameDictionary
        )
        {
            SheetData? sheetData = null;
            Worksheet worksheet = worksheetPart.Worksheet;
            for (int i = 0; i < worksheet.ChildElements.Count; i++)
            {
                Object obj = worksheet.ChildElements.GetItem(i);
                if (obj is SheetData)
                {
                    sheetData = (SheetData)obj;
                }
            }
            if (sheetData != null)
            {
                int rowCount = sheetData.ChildElements.Count;
                for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
                {
                    Row row = (Row)sheetData.ChildElements.GetItem(rowIndex);

                    int colCount = row.ChildElements.Count;
                    for (int colIndex = 0; colIndex < colCount; colIndex++)
                    {
                        Cell cell = (Cell)row.ChildElements.GetItem(colIndex);
                        string? cellName = cell.CellReference;

                        if (cell.CellFormula != null)
                        {
                            string cellFormulaString = cell.CellFormula.Text;
                            if (!String.IsNullOrEmpty(cellFormulaString))
                            {
                                ExcelReaderCell? excelReaderCell =
                                    GetOrCreateExcelReaderCell(cellName, cellsByNameDictionary);
                                if (excelReaderCell != null)
                                {
                                    excelReaderCell.SetFormula(cellFormulaString);
                                }
                            }
                        }
                    }
                }
            }
        }

        private static void ReadComments(
            string? sheetName,
            WorksheetPart worksheetPart,
            WorkbookPart workbookPart,
            Dictionary<string, ExcelReaderCell> cellsByNameDictionary
        )
        {
            foreach (
                WorksheetCommentsPart commentsPart in worksheetPart.GetPartsOfType<WorksheetCommentsPart>()
            )
            {
                var comments = commentsPart.Comments;
                if (comments != null)
                {
                    if (comments.CommentList != null)
                    {
                        foreach (Comment? comment in comments.CommentList)
                        {
                            if (comment != null)
                            {
                                string? cellName = comment.Reference;

                                string cellCommentString = comment.InnerText;
                                if (!String.IsNullOrEmpty(cellCommentString))
                                {
                                    ExcelReaderCell? excelReaderCell =
                                        GetOrCreateExcelReaderCell(cellName, cellsByNameDictionary);
                                    if (excelReaderCell != null)
                                    {
                                        excelReaderCell.SetComment(cellCommentString);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        private static ExcelReaderCell? GetOrCreateExcelReaderCell(
            string? cellName,
            Dictionary<string, ExcelReaderCell> cellsByNameDictionary
        )
        {
            ExcelReaderCell? excelReaderCell = null;
            if (cellName != null)
            {
                if (cellsByNameDictionary.ContainsKey(cellName))
                {
                    excelReaderCell = cellsByNameDictionary[cellName];
                }
                else
                {
                    excelReaderCell = new ExcelReaderCell();
                    cellsByNameDictionary.Add(cellName, excelReaderCell);
                }
            }
            return excelReaderCell;
        }
    }
}
