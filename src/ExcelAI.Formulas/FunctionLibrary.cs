using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using ExcelAI.Core.Models;

namespace ExcelAI.Formulas
{
    /// <summary>Read-only lookup over the Excel function knowledge base.</summary>
    public sealed class FunctionLibrary
    {
        private readonly Dictionary<string, FunctionInfo> _byName;

        public FunctionLibrary(IEnumerable<FunctionInfo> functions)
        {
            _byName = new Dictionary<string, FunctionInfo>(StringComparer.OrdinalIgnoreCase);
            foreach (var f in functions) _byName[f.Name] = f;
        }

        public IReadOnlyCollection<FunctionInfo> All => _byName.Values;

        public FunctionInfo Find(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            _byName.TryGetValue(FunctionNames.Canonical(name), out var f);
            return f;
        }

        public IEnumerable<FunctionInfo> Search(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return All.OrderBy(f => f.Name);
            var t = text.Trim();
            return All.Where(f => f.Name.IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                  f.Description.IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                  f.Category.IndexOf(t, StringComparison.OrdinalIgnoreCase) >= 0)
                      .OrderBy(f => f.Name.StartsWith(t, StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                      .ThenBy(f => f.Name);
        }

        private static FunctionLibrary _builtIn;

        /// <summary>The knowledge base shipped inside this assembly (Data/functions.txt).</summary>
        public static FunctionLibrary BuiltIn => _builtIn ??= new FunctionLibrary(LoadEmbedded());

        public static IReadOnlyList<FunctionInfo> LoadEmbedded()
        {
            var asm = typeof(FunctionLibrary).Assembly;
            var name = asm.GetManifestResourceNames().First(n => n.EndsWith("functions.txt", StringComparison.OrdinalIgnoreCase));
            using var stream = asm.GetManifestResourceStream(name);
            using var reader = new StreamReader(stream);
            return Parse(reader.ReadToEnd());
        }

        public static IReadOnlyList<FunctionInfo> Parse(string text)
        {
            var list = new List<FunctionInfo>();
            foreach (var raw in text.Split('\n'))
            {
                var line = raw.TrimEnd('\r');
                if (line.Length == 0 || line.StartsWith("#")) continue;
                var f = line.Split('|');
                if (f.Length != 7) throw new InvalidDataException("Malformed function knowledge base line: " + line);
                list.Add(new FunctionInfo
                {
                    Name = f[0].Trim().ToUpperInvariant(),
                    Category = f[1].Trim(),
                    MinLevel = ParseLevel(f[2].Trim()),
                    Volatile = f[3].Trim() == "1",
                    Arguments = f[4].Trim(),
                    Description = f[5].Trim(),
                    Example = f[6].Trim()
                });
            }
            return list;
        }

        public static ExcelVersionLevel ParseLevel(string s) => s switch
        {
            "2007" => ExcelVersionLevel.Excel2007,
            "2010" => ExcelVersionLevel.Excel2010,
            "2013" => ExcelVersionLevel.Excel2013,
            "2016" => ExcelVersionLevel.Excel2016,
            "2019" => ExcelVersionLevel.Excel2019,
            "2021" => ExcelVersionLevel.Excel2021,
            "2024" => ExcelVersionLevel.Excel2024,
            "365" => ExcelVersionLevel.Microsoft365,
            _ => throw new InvalidDataException("Unknown Excel version level: " + s)
        };
    }
}
