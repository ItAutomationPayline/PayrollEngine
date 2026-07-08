using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OfficeOpenXml;
using PayrollOutputEngine.Engine;
using PayrollOutputEngine.Models;
using PayrollOutputEngine.Services;

namespace PayrollOutputEngine
{
    public class Program
    {
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static string inputFolder = Path.Combine(basePath, "Input");
        public static string outputRoot = Path.Combine(basePath, "Output");

        public static string payrollInputFile;
        public static string configFile;
        public static string runFolder;
        public static string clientName;

        public static void Main(string[] args)
        {
            try
            {
                // TODO: set your EPPlus license context here once, matching your installed version, e.g.:
                //   EPPlus 5/6/7 : ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial; (or .Commercial)
                //   EPPlus 8+    : ExcelPackage.License.SetNonCommercialPersonal("Your Name"); (or SetCommercial(key))

                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

                Directory.CreateDirectory(inputFolder);
                Directory.CreateDirectory(outputRoot);

                Console.WriteLine("Drop the payroll input file in the INPUT folder.");
                Console.WriteLine("Make sure the Mapping_Config file is in the client's OUTPUT folder (Output\\<Client>\\), then press ENTER.");
                Console.ReadLine();

                LocateFiles();
                PrepareClientFolder(payrollInputFile);
                LocateConfigFile();
                Logger.RunFolder = runFolder;

                Logger.Log("Using payroll input file : " + Path.GetFileName(payrollInputFile));
                Logger.Log("Using mapping config file : " + Path.GetFileName(configFile));
                Logger.Log("Client detected : " + clientName);
                if (payrollInputFile.ToLower().Replace("_"," ").Contains("ua brands"))
                {
                    RenameMasterPayrollSheet(payrollInputFile);
                }
                MappingConfigModel config = ConfigLoader.Load(configFile);
                Logger.Log($"Loaded config: {config.Outputs.Count} output definition(s), {config.Columns.Count} column mapping(s), " +
                           $"{config.Lookups.Count} lookup(s), {config.ReferenceFiles.Count} reference file role(s).");

                var lookups = new LookupService(config, inputFolder);
                var builder = new OutputBuilder(lookups);
                int fileCounter = 1;

                using (var inputPackage = new ExcelPackage(new FileInfo(payrollInputFile)))
                {
                    // Group output definitions by TargetWorkbook so that several definitions can be
                    // written as separate sheets into a single workbook. A blank TargetWorkbook means
                    // "its own workbook" - we give each such definition a unique group key so it stays
                    // one-file-per-output (legacy behavior). Config order is preserved within a group.
                    var groups = new List<List<OutputDefinition>>();
                    var groupIndexByKey = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                    int soloCounter = 0;

                    foreach (var def in config.Outputs)
                    {
                        string key = string.IsNullOrWhiteSpace(def.TargetWorkbook)
                            ? "__solo__" + (soloCounter++)
                            : def.TargetWorkbook.Trim();

                        if (!groupIndexByKey.TryGetValue(key, out int gi))
                        {
                            gi = groups.Count;
                            groupIndexByKey[key] = gi;
                            groups.Add(new List<OutputDefinition>());
                        }
                        groups[gi].Add(def);
                    }

                    foreach (var grp in groups)
                    {
                        var withColumns = grp
                            .Select(d => (def: d, columns: config.ColumnsFor(d.OutputId)))
                            .ToList();
                        builder.BuildWorkbook(withColumns, inputPackage, payrollInputFile, runFolder, clientName, ref fileCounter);
                    }
                }

                Logger.Log("Automation completed. Output folder: " + runFolder);
                Console.WriteLine("Done. Output folder: " + runFolder);
                Console.ReadLine();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Main Error : " + ex.Message);
                Logger.Log("Main Error : " + ex.Message);
            }
        }
        public static void RenameMasterPayrollSheet(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("File path must not be empty.", nameof(filePath));

            var file = new FileInfo(filePath);
            if (!file.Exists)
                throw new FileNotFoundException("Workbook not found.", filePath);

            // EPPlus license setup (required, API differs by version):
            // EPPlus 5–7:  ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            // EPPlus 8+:   ExcelPackage.License.SetNonCommercialPersonal("Your Name");
            // Set whichever matches the EPPlus version you have installed, once at app startup.

            using (var package = new ExcelPackage(file))
            {
                var worksheet = package.Workbook.Worksheets
                    .FirstOrDefault(ws => ws.Name.StartsWith("Master Payroll", StringComparison.OrdinalIgnoreCase));

                if (worksheet == null)
                {
                    throw new InvalidOperationException(
                        "No sheet starting with 'Master Payroll' was found in the workbook.");
                }

                const string targetName = "Master Payroll";

                if (!worksheet.Name.Equals(targetName, StringComparison.Ordinal))
                {
                    worksheet.Name = targetName;
                    package.Save();
                }
            }
        }
        //-----------------------------------
        // LOCATE FILES
        // (ported from QC_Automation.Program.LocateFiles - extended to also find the Mapping Config file)
        //-----------------------------------
        public static void LocateFiles()
        {
            payrollInputFile = Directory.GetFiles(inputFolder, "*Payroll_Data*.xlsx").FirstOrDefault()
                ?? Directory.GetFiles(inputFolder, "*.xls*")
                    .FirstOrDefault(f => !FileNameContains(f, "config") && !FileNameContains(f, "mapping"));

            if (payrollInputFile == null)
                throw new FileNotFoundException("No payroll input file found in the Input folder.");

            Console.WriteLine("Using Payroll Input File : " + Path.GetFileName(payrollInputFile));
        }

        //-----------------------------------
        // LOCATE CONFIG FILE
        // The Mapping Config file is stored per-client in the client's OUTPUT root folder
        // (Output/<client>/), NOT in the Input folder and NOT in the dated run sub-folder.
        // Identified by a file name containing 'Config' or 'Mapping'. Errors out if not found
        // in the client folder (no fallback to the Input folder).
        //-----------------------------------
        public static void LocateConfigFile()
        {
            string clientRoot = Path.Combine(outputRoot, clientName);

            if (!Directory.Exists(clientRoot))
                throw new DirectoryNotFoundException(
                    $"Client folder not found: '{clientRoot}'. Create it and place the Mapping Config file inside.");

            configFile = Directory.GetFiles(clientRoot, "*.xlsx")
                .FirstOrDefault(f => FileNameContains(f, "config") || FileNameContains(f, "mapping"));

            if (configFile == null)
                throw new FileNotFoundException(
                    $"No Mapping Config file found in the client folder '{clientRoot}' " +
                    "(file name must contain 'Config' or 'Mapping'). The config must live in the client folder.");

            Console.WriteLine("Using Mapping Config File : " + Path.GetFileName(configFile));
        }

        private static bool FileNameContains(string filePath, string text) =>
            Path.GetFileName(filePath).ToLower().Contains(text);

        //-----------------------------------
        // PREPARE CLIENT FOLDER
        // (ported as-is from QC_Automation.Program.PrepareClientFolder, with an "Unmatched" fallback
        //  added so runFolder is never left null if no client folder name matches the input file.)
        //-----------------------------------
        public static void PrepareClientFolder(string inputFile)
        {
            string filename = Path.GetFileName(inputFile).ToLower();
            string formattedDate = DateTime.Now.ToString("yyyyMMdd");

            string[] directories = Directory.GetDirectories(outputRoot);

            foreach (string dir in directories)
            {
                string folderName = Path.GetFileName(dir);
                string folderLower = folderName.ToLower();

                if (!folderLower.Contains(" "))
                {
                    if (filename.Contains(folderLower))
                    {
                        SetClientFolder(folderName, formattedDate);
                        return;
                    }
                }
                else
                {
                    string[] parts = folderLower.Split(' ');
                    int matchCount = parts.Count(part => filename.Contains(part));

                    if (matchCount == parts.Length)
                    {
                        SetClientFolder(folderName, formattedDate);
                        return;
                    }
                }
            }

            // No existing client folder matched the input file name.
            // Original QC_Automation code leaves runFolder/clientName null in this case; here we fall
            // back to an "Unmatched" folder so the run never crashes on a null path further downstream.
            SetClientFolder("Unmatched", formattedDate);
            Console.WriteLine("WARNING: No client folder matched the input file name. Using 'Unmatched'.");
        }

        private static void SetClientFolder(string client, string formattedDate)
        {
            clientName = client;
            runFolder = Path.Combine(outputRoot, clientName, formattedDate + " " + clientName);
            Directory.CreateDirectory(runFolder);

            Console.WriteLine("Client Detected : " + clientName);
            Console.WriteLine("Output Folder Created : " + runFolder);
        }
    }
}
