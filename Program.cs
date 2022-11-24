using ExcelReader.Cli;
using System;

namespace ExcelReader
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                CommandLineArguments commandLineArguments = FactoryCommandLineArguments.NewInstance(args);
                if (commandLineArguments != null)
                {
                    string mode = commandLineArguments.GetMode();
                    if ("read".Equals(mode))
                    {
                        ReadCommandLineArguments readCommandLineArguments =
                            commandLineArguments.GetReadCommandLineArguments();
                        new ExcelReader(readCommandLineArguments).Work();
                    }
                    else
                    {
                        Console.Error.WriteLine("ERROR - invalid mode");
                    }
                }
                else
                {
                    Console.Error.WriteLine("ERROR - invalid command line arguments");
                }
            }
            catch (Exception exc)
            {
                Console.Error.WriteLine(exc);
            }
        }
    }
}
