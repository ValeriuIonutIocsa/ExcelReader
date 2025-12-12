namespace ExcelReader.Cli
{
    public class ReadCommandLineArguments(
        string excelFilePathString,
        HashSet<string> partsToReadHashSet,
        string outputXmlFilePathString)
    {
        private string excelFilePathString = excelFilePathString;
        private HashSet<string> partsToReadHashSet = partsToReadHashSet;
        private string outputXmlFilePathString = outputXmlFilePathString;

        public string GetExcelFilePathString()
        {
            return excelFilePathString;
        }

        public HashSet<string> GetPartsToReadHashSet()
        {
            return partsToReadHashSet;
        }

        public string GetOutputXmlFilePathString()
        {
            return outputXmlFilePathString;
        }
    }
}
