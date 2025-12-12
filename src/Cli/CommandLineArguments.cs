namespace ExcelReader.Cli
{
    public class CommandLineArguments(
        string mode,
        ReadCommandLineArguments readCommandLineArguments)
    {
        private string mode = mode;
        private ReadCommandLineArguments readCommandLineArguments = readCommandLineArguments;

        public string GetMode()
        {
            return mode;
        }

        public ReadCommandLineArguments GetReadCommandLineArguments()
        {
            return readCommandLineArguments;
        }
    }
}
