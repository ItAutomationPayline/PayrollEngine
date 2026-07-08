using System;
using System.IO;

namespace PayrollOutputEngine.Services
{
    public static class Logger
    {
        public static string RunFolder { get; set; }

        public static void Log(string message)
        {
            Console.WriteLine(message);
            try
            {
                if (string.IsNullOrWhiteSpace(RunFolder)) return;
                string logFile = Path.Combine(RunFolder, DateTime.Now.ToString("dd_MM_yyyy") + "_run.log");
                File.AppendAllText(logFile, $"{DateTime.Now} : {message}{Environment.NewLine}");
            }
            catch
            {
                Console.WriteLine("Logging failed.");
            }
        }
    }
}
