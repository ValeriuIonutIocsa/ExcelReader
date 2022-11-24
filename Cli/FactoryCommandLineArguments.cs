using System;
using System.Collections.Generic;

namespace ExcelReader.Cli
{
    public class FactoryCommandLineArguments
    {
        private FactoryCommandLineArguments()
        {
        }

        public static CommandLineArguments NewInstance(string[] args)
        {
            CommandLineArguments commandLineArguments = null;

            Dictionary<string, string> argDictionary = new Dictionary<string, string>();
            foreach (string arg in args)
            {

                if (arg.StartsWith("--") && arg.Length >= 5)
                {

                    string tmp = arg.Substring(2);
                    string[] parts = tmp.Split('=');
                    if (parts.Length == 2)
                    {

                        string key = parts[0];
                        string value = parts[1];
                        argDictionary.Add(key, value);
                    }
                }
            }

            string mode;
            argDictionary.TryGetValue("mode", out mode);
            if ("read".Equals(mode))
            {
                string excelFilePathString;
                argDictionary.TryGetValue("excel_file_path", out excelFilePathString);

                string partsToReadString;
                argDictionary.TryGetValue("parts_to_read", out partsToReadString);                
                string[] partsToReadArray = partsToReadString.Split(',');
                HashSet<string> partsToReadHashSet = new HashSet<string>(partsToReadArray);

                string outputXmlFilePathString;
                argDictionary.TryGetValue("output_xml_file_path", out outputXmlFilePathString);

                ReadCommandLineArguments readCommandLineArguments = new ReadCommandLineArguments(
                    excelFilePathString, partsToReadHashSet, outputXmlFilePathString);

                commandLineArguments = new CommandLineArguments(mode, readCommandLineArguments);
            }
            else
            {
                Console.Error.WriteLine("ERROR - invalid \"mode\" command line argument!");
                commandLineArguments = null;
            }

            return commandLineArguments;
        }
    }
}
