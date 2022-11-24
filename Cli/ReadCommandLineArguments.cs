using System.Collections.Generic;

namespace ExcelReader.Cli
{
    public class ReadCommandLineArguments
    {
        private string excelFilePathString;
        private HashSet<string> partsToReadHashSet;
        private string outputXmlFilePathString;      

        public ReadCommandLineArguments(
            string excelFilePathString,
            HashSet<string> partsToReadHashSet,
            string outputXmlFilePathString)
        {            
            this.excelFilePathString = excelFilePathString;
            this.partsToReadHashSet = partsToReadHashSet;
            this.outputXmlFilePathString = outputXmlFilePathString;
        }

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
