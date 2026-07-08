using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OfficeOpenXml;
using PayrollOutputEngine.Models;

namespace PayrollOutputEngine.Services
{
    public class LookupService
    {
        private readonly MappingConfigModel _config;
        private readonly string _inputFolder;
        private readonly Dictionary<string, string> _resolvedFiles = new Dictionary<string, string>();
        private readonly Dictionary<string, Dictionary<string, string>> _cache = new Dictionary<string, Dictionary<string, string>>();

        public LookupService(MappingConfigModel config, string inputFolder)
        {
            _config = config;
            _inputFolder = inputFolder;
        }

        /// <summary>Finds the actual file on disk for a logical ReferenceFileRole (e.g. "AscendCodes"), using the wildcard pattern from the ReferenceFiles config sheet.</summary>
        public string ResolveReferenceFile(string role)
        {
            if (string.IsNullOrWhiteSpace(role)) return null;
            if (_resolvedFiles.TryGetValue(role, out string cached)) return cached;

            var def = _config.ReferenceFiles.FirstOrDefault(d =>
                string.Equals(d.ReferenceFileRole, role, StringComparison.OrdinalIgnoreCase));

            string match = null;
            if (def != null && !string.IsNullOrWhiteSpace(def.FileNamePattern) && Directory.Exists(_inputFolder))
            {
                match = Directory.GetFiles(_inputFolder, def.FileNamePattern).FirstOrDefault();
            }

            _resolvedFiles[role] = match;
            if (match == null)
                Logger.Log($"WARNING: Reference file role '{role}' could not be resolved to a file in {_inputFolder}.");

            return match;
        }

        /// <summary>Resolves rawValue through the named lookup table; returns rawValue unchanged if the lookup or key is not found.</summary>
        public string Resolve(string lookupName, string rawValue)
        {
            var def = _config.Lookups.FirstOrDefault(l =>
                string.Equals(l.LookupName, lookupName, StringComparison.OrdinalIgnoreCase));

            if (def == null)
            {
                Logger.Log($"WARNING: Lookup '{lookupName}' is not defined in the Lookups sheet.");
                return rawValue;
            }

            var table = GetOrBuildTable(def);
            string key = Normalizer.Apply(rawValue, def.KeyNormalization);

            return table.TryGetValue(key, out string value) ? value : rawValue;
        }

        private Dictionary<string, string> GetOrBuildTable(LookupDefinition def)
        {
            if (_cache.TryGetValue(def.LookupName, out var existing)) return existing;

            var table = new Dictionary<string, string>();
            string filePath = ResolveReferenceFile(def.ReferenceFileRole);

            if (filePath != null && File.Exists(filePath))
            {
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    var sheet = SheetUtils.GetSheet(package, def.ReferenceSheet);
                    if (sheet?.Dimension != null)
                    {
                        var headerMap = SheetUtils.BuildHeaderMap(sheet);
                        int keyCol = SheetUtils.GetColumnNumber(headerMap, def.KeyColumnHeader);
                        int valCol = SheetUtils.GetColumnNumber(headerMap, def.ValueColumnHeader);

                        if (keyCol > 0 && valCol > 0)
                        {
                            int lastRow = sheet.Dimension.End.Row;
                            for (int r = 2; r <= lastRow; r++)
                            {
                                string rawKey = sheet.Cells[r, keyCol].Text;
                                if (string.IsNullOrWhiteSpace(rawKey)) continue;

                                string key = Normalizer.Apply(rawKey, def.KeyNormalization);
                                if (!table.ContainsKey(key))
                                    table[key] = sheet.Cells[r, valCol].Text;
                            }
                        }
                        else
                        {
                            Logger.Log($"WARNING: Lookup '{def.LookupName}' - key/value header not found in sheet '{def.ReferenceSheet}'.");
                        }
                    }
                    else
                    {
                        Logger.Log($"WARNING: Lookup '{def.LookupName}' - sheet '{def.ReferenceSheet}' not found in {Path.GetFileName(filePath)}.");
                    }
                }
            }

            _cache[def.LookupName] = table;
            return table;
        }
    }
}
