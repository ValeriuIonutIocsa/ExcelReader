namespace ExcelReader.Cli
{
    public class CommandLineArguments
    {
        private string mode;
        private ReadCommandLineArguments readCommandLineArguments;

        public CommandLineArguments(
            string mode,
            ReadCommandLineArguments readCommandLineArguments)
        {            
            this.mode = mode;
            this.readCommandLineArguments = readCommandLineArguments;
        }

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
