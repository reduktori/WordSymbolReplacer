using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml;

namespace WordSymbolReplacer
{
    class ReplaceRule
    {
        public string Find;
        public string Replace;
        public int Count;

        public ReplaceRule(string find, string replace)
        {
            Find = find;
            Replace = replace;
        }
    }

    class Program
    {
        const string WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string XmlNs = "http://www.w3.org/XML/1998/namespace";
        const string ConfigFileName = "replacements.txt";

        static readonly HashSet<string> SkippedXmlNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "styles.xml",
            "stylesWithEffects.xml",
            "fontTable.xml",
            "settings.xml",
            "webSettings.xml",
            "numbering.xml",
            "people.xml"
        };

        static readonly HashSet<string> ConvertibleExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".doc",
            ".rtf",
            ".odt"
        };

        static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Console.InputEncoding = Encoding.UTF8;

            bool inPlace = false;
            bool noPause = false;
            string customConfigPath = null;
            var files = new List<string>();

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i];
                if (string.Equals(arg, "--in-place", StringComparison.OrdinalIgnoreCase))
                {
                    inPlace = true;
                }
                else if (string.Equals(arg, "--no-pause", StringComparison.OrdinalIgnoreCase))
                {
                    noPause = true;
                }
                else if (string.Equals(arg, "--config", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    customConfigPath = args[++i].Trim().Trim('"');
                }
                else if (!string.IsNullOrWhiteSpace(arg))
                {
                    files.Add(arg.Trim().Trim('"'));
                }
            }

            string configPath = string.IsNullOrEmpty(customConfigPath)
                ? Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileName)
                : Path.GetFullPath(customConfigPath);

            EnsureDefaultConfig(configPath);

            bool interactive = files.Count == 0;
            if (interactive)
            {
                while (true)
                {
                    var previewRules = LoadRules(configPath);
                    Console.WriteLine("=== WordSymbolReplacer ===");
                    Console.WriteLine("\u041F\u0440\u0430\u0432\u0438\u043B\u0430 \u0437\u0430\u043C\u0435\u043D\u044B (\u0437\u0430\u0433\u0440\u0443\u0436\u0435\u043D\u043E: " + previewRules.Count + "): " + configPath);
                    foreach (var r in previewRules)
                    {
                        Console.WriteLine("  " + FormatRuleForDisplay(r));
                    }
                    Console.WriteLine();
                    Console.WriteLine("\u041F\u043E\u0434\u0434\u0435\u0440\u0436\u0438\u0432\u0430\u044E\u0442\u0441\u044F: .docx, \u0430 \u0442\u0430\u043A\u0436\u0435 .doc / .rtf / .odt (\u0430\u0432\u0442\u043E\u043A\u043E\u043D\u0432\u0435\u0440\u0442\u0430\u0446\u0438\u044F \u0432 .docx \u0447\u0435\u0440\u0435\u0437 Word)");
                    Console.WriteLine("\u0412\u0432\u0435\u0434\u0438\u0442\u0435 \u00ABn\u00BB \u0447\u0442\u043E\u0431\u044B \u043E\u0442\u043A\u0440\u044B\u0442\u044C \u0441\u043F\u0438\u0441\u043E\u043A \u0437\u0430\u043C\u0435\u043D \u0432 \u0411\u043B\u043E\u043A\u043D\u043E\u0442\u0435, \u0438\u043B\u0438 Enter \u0434\u043B\u044F \u0432\u044B\u0445\u043E\u0434\u0430.");
                    Console.Write("\u041F\u0435\u0440\u0435\u0442\u0430\u0449\u0438\u0442\u0435 \u0444\u0430\u0439\u043B \u0441\u044E\u0434\u0430 \u0438 \u043D\u0430\u0436\u043C\u0438\u0442\u0435 Enter: ");

                    string input = Console.ReadLine();
                    if (string.IsNullOrWhiteSpace(input))
                        return 0;

                    string trimmed = input.Trim().Trim('"');
                    if (string.Equals(trimmed, "n", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmed, "\u0442", StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            Process.Start("notepad.exe", "\"" + configPath + "\"");
                            Console.WriteLine("\u041E\u0442\u043A\u0440\u044B\u0442 \u0444\u0430\u0439\u043B \u043D\u0430\u0441\u0442\u0440\u043E\u0435\u043A. \u041F\u043E\u0441\u043B\u0435 \u0441\u043E\u0445\u0440\u0430\u043D\u0435\u043D\u0438\u044F \u043D\u0430\u0436\u043C\u0438\u0442\u0435 Enter, \u0447\u0442\u043E\u0431\u044B \u043E\u0431\u043D\u043E\u0432\u0438\u0442\u044C \u0441\u043F\u0438\u0441\u043E\u043A...");
                            Console.ReadLine();
                            Console.WriteLine();
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine("\u041D\u0435 \u0443\u0434\u0430\u043B\u043E\u0441\u044C \u043E\u0442\u043A\u0440\u044B\u0442\u044C \u0411\u043B\u043E\u043A\u043D\u043E\u0442: " + ex.Message);
                        }
                        continue;
                    }

                    files.Add(trimmed);
                    break;
                }
            }

            List<ReplaceRule> rules;
            try
            {
                rules = LoadRules(configPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("\u041E\u0428\u0418\u0411\u041A\u0410 \u0447\u0442\u0435\u043D\u0438\u044F \u043D\u0430\u0441\u0442\u0440\u043E\u0435\u043A \"" + configPath + "\": " + ex.Message);
                return 1;
            }

            if (rules.Count == 0)
            {
                Console.WriteLine("\u0412 \u0444\u0430\u0439\u043B\u0435 \u043D\u0430\u0441\u0442\u0440\u043E\u0435\u043A \u043D\u0435\u0442 \u043D\u0438 \u043E\u0434\u043D\u043E\u0433\u043E \u043F\u0440\u0430\u0432\u0438\u043B\u0430: " + configPath);
                return 1;
            }

            int exitCode = 0;
            foreach (var file in files)
            {
                try
                {
                    foreach (var r in rules)
                        r.Count = 0;
                    ProcessFile(file, rules, inPlace, configPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine();
                    Console.WriteLine("\u041E\u0428\u0418\u0411\u041A\u0410 \u043F\u0440\u0438 \u043E\u0431\u0440\u0430\u0431\u043E\u0442\u043A\u0435 \"" + file + "\": " + ex.Message);
                    exitCode = 1;
                }
            }

            if (interactive && !noPause)
            {
                Console.WriteLine();
                Console.Write("\u041D\u0430\u0436\u043C\u0438\u0442\u0435 Enter \u0434\u043B\u044F \u0432\u044B\u0445\u043E\u0434\u0430...");
                Console.ReadLine();
            }

            return exitCode;
        }

        static void EnsureDefaultConfig(string configPath)
        {
            if (File.Exists(configPath))
                return;

            string dir = Path.GetDirectoryName(Path.GetFullPath(configPath));
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            var sb = new StringBuilder();
            sb.AppendLine("# \u0421\u043F\u0438\u0441\u043E\u043A \u0437\u0430\u043C\u0435\u043D \u0434\u043B\u044F WordSymbolReplacer");
            sb.AppendLine("# \u0424\u043E\u0440\u043C\u0430\u0442: \u0447\u0442\u043E \u0438\u0441\u043A\u0430\u0442\u044C => \u043D\u0430 \u0447\u0442\u043E \u043C\u0435\u043D\u044F\u0442\u044C");
            sb.AppendLine("# \u041C\u043E\u0436\u043D\u043E \u043C\u0435\u043D\u044F\u0442\u044C, \u0443\u0434\u0430\u043B\u044F\u0442\u044C \u0438 \u0434\u043E\u0431\u0430\u0432\u043B\u044F\u0442\u044C \u0441\u0438\u043C\u0432\u043E\u043B\u044B, \u0441\u043B\u043E\u0432\u0430 \u0438\u043B\u0438 \u0444\u0440\u0430\u0437\u044B.");
            sb.AppendLine("# \u0421\u0442\u0440\u043E\u043A\u0438, \u043D\u0430\u0447\u0438\u043D\u0430\u044E\u0449\u0438\u0435\u0441\u044F \u0441 #, \u0438\u0433\u043D\u043E\u0440\u0438\u0440\u0443\u044E\u0442\u0441\u044F.");
            sb.AppendLine("# \u0421\u043F\u0435\u0446\u043E\u0431\u043E\u0437\u043D\u0430\u0447\u0435\u043D\u0438\u044F: \\s = \u043F\u0440\u043E\u0431\u0435\u043B, \\t = \u0442\u0430\u0431\u0443\u043B\u044F\u0446\u0438\u044F, \\nbsp = \u043D\u0435\u0440\u0430\u0437\u0440\u044B\u0432\u043D\u044B\u0439 \u043F\u0440\u043E\u0431\u0435\u043B, \\shy = \u043C\u044F\u0433\u043A\u0438\u0439 \u043F\u0435\u0440\u0435\u043D\u043E\u0441, \\\\ = \u043E\u0431\u0440\u0430\u0442\u043D\u044B\u0439 \u0441\u043B\u044D\u0448.");
            sb.AppendLine("#");
            sb.AppendLine("# \u0428\u043F\u0430\u0440\u0433\u0430\u043B\u043A\u0430 \u043F\u043E \u0441\u043F\u0435\u0446\u0441\u0438\u043C\u0432\u043E\u043B\u0430\u043C (\u043C\u043E\u0436\u043D\u043E \u043F\u0440\u043E\u0441\u0442\u043E \u043A\u043E\u043F\u0438\u0440\u043E\u0432\u0430\u0442\u044C):");
            sb.AppendLine("#   \u0422\u0438\u0440\u0435 \u0438 \u043C\u0438\u043D\u0443\u0441\u044B:  \u2014 (\u0434\u043B\u0438\u043D\u043D\u043E\u0435)  \u2013 (\u0441\u0440\u0435\u0434\u043D\u0435\u0435)  \u2015 (\u0433\u043E\u0440\u0438\u0437\u043E\u043D\u0442. \u0447\u0435\u0440\u0442\u0430)  \u2012 (\u0446\u0438\u0444\u0440\u043E\u0432\u043E\u0435)  \u2212 (\u043C\u0438\u043D\u0443\u0441)");
            sb.AppendLine("#   \u041A\u0430\u0432\u044B\u0447\u043A\u0438:        \u00AB \u00BB (\u0451\u043B\u043E\u0447\u043A\u0438)  \u201E \u201C \u201D (\u043B\u0430\u043F\u043A\u0438 / \u0430\u043D\u0433\u043B\u0438\u0439\u0441\u043A\u0438\u0435)  \u2018 \u2019 (\u043E\u0434\u0438\u043D\u043E\u0447\u043D\u044B\u0435 / \u0430\u043F\u043E\u0441\u0442\u0440\u043E\u0444)");
            sb.AppendLine("#   \u0422\u0438\u043F\u043E\u0433\u0440\u0430\u0444\u0438\u043A\u0430:    \u2026 (\u043C\u043D\u043E\u0433\u043E\u0442\u043E\u0447\u0438\u0435)  \u2116 (\u043D\u043E\u043C\u0435\u0440)  \u00A7 (\u043F\u0430\u0440\u0430\u0433\u0440\u0430\u0444)  \u2022 (\u0442\u043E\u0447\u043A\u0430-\u043C\u0430\u0440\u043A\u0435\u0440)");
            sb.AppendLine("#   \u041F\u0440\u043E\u0447\u0438\u0435 \u0437\u043D\u0430\u043A\u0438:   \u00B0 (\u0433\u0440\u0430\u0434\u0443\u0441)  \u00B1 (\u043F\u043B\u044E\u0441-\u043C\u0438\u043D\u0443\u0441)  \u00D7 (\u0443\u043C\u043D\u043E\u0436\u0438\u0442\u044C)  \u00A9 \u00AE \u2122  \u2190 \u2192 (\u0441\u0442\u0440\u0435\u043B\u043A\u0438)");
            sb.AppendLine("#   \u041D\u0435\u0432\u0438\u0434\u0438\u043C\u044B\u0435:      \\nbsp (\u043D\u0435\u0440\u0430\u0437\u0440\u044B\u0432\u043D\u044B\u0439 \u043F\u0440\u043E\u0431\u0435\u043B)  \\shy (\u043C\u044F\u0433\u043A\u0438\u0439 \u043F\u0435\u0440\u0435\u043D\u043E\u0441)");
            sb.AppendLine("#");
            sb.AppendLine("# \u041F\u0440\u0438\u043C\u0435\u0440\u044B:");
            sb.AppendLine("#   \u2026 => ...");
            sb.AppendLine("#   \u201C => \"");
            sb.AppendLine("#   \u201D => \"");
            sb.AppendLine("#   \\nbsp => \\s");
            sb.AppendLine("#   \\shy =>");
            sb.AppendLine("#   \u0442.\u0434. => \u0438 \u0442\u0430\u043A \u0434\u0430\u043B\u0435\u0435");
            sb.AppendLine("#   \u043B\u0438\u0448\u043D\u0435\u0435 \u0441\u043B\u043E\u0432\u043E =>");
            sb.AppendLine("#   \\s\\s => \\s");
            sb.AppendLine();
            sb.AppendLine("--- => -");
            sb.AppendLine("\u2014 => -");
            sb.AppendLine("\u2013 => -");
            sb.AppendLine("\u00AB => \"");
            sb.AppendLine("\u00BB => \"");
            sb.AppendLine("\u0451 => \u0435");
            sb.AppendLine("\u0401 => \u0415");
            sb.AppendLine("\u044A => \u044C");
            sb.AppendLine("\u042A => \u042C");

            File.WriteAllText(configPath, sb.ToString(), new UTF8Encoding(true));
        }

        static List<ReplaceRule> LoadRules(string configPath)
        {
            var rules = new List<ReplaceRule>();
            string[] lines = File.ReadAllLines(configPath, Encoding.UTF8);

            foreach (var rawLine in lines)
            {
                string line = rawLine;
                if (line.Length > 0 && line[0] == '\uFEFF')
                    line = line.Substring(1);

                string trimmedStart = line.TrimStart();
                if (trimmedStart.Length == 0 || trimmedStart.StartsWith("#"))
                    continue;

                int sepIdx = line.IndexOf("=>", StringComparison.Ordinal);
                if (sepIdx < 0)
                    continue;

                string find = UnescapeValue(line.Substring(0, sepIdx).Trim());
                string replace = UnescapeValue(line.Substring(sepIdx + 2).Trim());

                if (find.Length == 0)
                    continue;

                rules.Add(new ReplaceRule(find, replace));
            }

            return rules;
        }

        static string UnescapeValue(string value)
        {
            if (value.IndexOf('\\') < 0)
                return value;

            var sb = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (c == '\\' && i + 1 < value.Length)
                {
                    if (string.Compare(value, i, "\\nbsp", 0, 5, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        sb.Append('\u00A0');
                        i += 4;
                        continue;
                    }
                    if (string.Compare(value, i, "\\shy", 0, 4, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        sb.Append('\u00AD');
                        i += 3;
                        continue;
                    }
                    char next = value[i + 1];
                    if (next == 's') { sb.Append(' '); i++; continue; }
                    if (next == 't') { sb.Append('\t'); i++; continue; }
                    if (next == '\\') { sb.Append('\\'); i++; continue; }
                }
                sb.Append(c);
            }
            return sb.ToString();
        }

        static string FormatRuleForDisplay(ReplaceRule r)
        {
            string f = EscapeForDisplay(r.Find);
            string rep = r.Replace.Length == 0 ? "(\u0443\u0434\u0430\u043B\u0438\u0442\u044C)" : "\"" + EscapeForDisplay(r.Replace) + "\"";
            return "\"" + f + "\" -> " + rep;
        }

        static string EscapeForDisplay(string s)
        {
            return s.Replace("\t", "\\t");
        }

        static string ConvertToDocxWithWord(string inputPath, string targetDocxPath)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException(
                    "\u0414\u043B\u044F \u0430\u0432\u0442\u043E\u043C\u0430\u0442\u0438\u0447\u0435\u0441\u043A\u043E\u0439 \u043A\u043E\u043D\u0432\u0435\u0440\u0442\u0430\u0446\u0438\u0438 " + Path.GetExtension(inputPath) +
                    " \u0432 .docx \u0442\u0440\u0435\u0431\u0443\u0435\u0442\u0441\u044F \u0443\u0441\u0442\u0430\u043D\u043E\u0432\u043B\u0435\u043D\u043D\u044B\u0439 Microsoft Word.");
            }

            object wordApp = null;
            object docs = null;
            object doc = null;

            try
            {
                wordApp = Activator.CreateInstance(wordType);
                wordType.InvokeMember("Visible", BindingFlags.SetProperty, null, wordApp, new object[] { false });
                wordType.InvokeMember("DisplayAlerts", BindingFlags.SetProperty, null, wordApp, new object[] { 0 });

                docs = wordType.InvokeMember("Documents", BindingFlags.GetProperty, null, wordApp, null);
                doc = docs.GetType().InvokeMember(
                    "Open",
                    BindingFlags.InvokeMethod,
                    null,
                    docs,
                    new object[] { inputPath, false, true } // FileName, ConfirmConversions, ReadOnly
                );

                // wdFormatXMLDocument = 12 (.docx)
                object[] saveArgs = new object[] { targetDocxPath, 12 };
                try
                {
                    doc.GetType().InvokeMember("SaveAs2", BindingFlags.InvokeMethod, null, doc, saveArgs);
                }
                catch
                {
                    doc.GetType().InvokeMember("SaveAs", BindingFlags.InvokeMethod, null, doc, saveArgs);
                }

                return targetDocxPath;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, doc, new object[] { false }); } catch { }
                    try { Marshal.ReleaseComObject(doc); } catch { }
                }
                if (docs != null)
                {
                    try { Marshal.ReleaseComObject(docs); } catch { }
                }
                if (wordApp != null)
                {
                    try { wordType.InvokeMember("Quit", BindingFlags.InvokeMethod, null, wordApp, new object[] { false }); } catch { }
                    try { Marshal.ReleaseComObject(wordApp); } catch { }
                }
            }
        }

        static bool ShouldProcessEntry(string entryFullName)
        {
            string normalized = entryFullName.Replace('\\', '/');
            if (!normalized.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
                return false;
            if (!normalized.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                return false;
            if (normalized.StartsWith("word/theme/", StringComparison.OrdinalIgnoreCase))
                return false;
            string fileName = Path.GetFileName(normalized);
            if (SkippedXmlNames.Contains(fileName))
                return false;
            return true;
        }

        static bool IsTextElement(XmlNode node)
        {
            if (node == null || node.NodeType != XmlNodeType.Element)
                return false;
            if (node.LocalName != "t")
                return false;
            return node.NamespaceURI == WordNs || node.NamespaceURI == DrawingNs;
        }

        static bool IsParagraphElement(XmlNode node)
        {
            if (node == null || node.NodeType != XmlNodeType.Element)
                return false;
            if (node.LocalName != "p")
                return false;
            return node.NamespaceURI == WordNs || node.NamespaceURI == DrawingNs;
        }

        static void ProcessFile(string inputPath, List<ReplaceRule> rules, bool inPlace, string configPath)
        {
            string fullInputPath = Path.GetFullPath(inputPath);
            if (!File.Exists(fullInputPath))
                throw new FileNotFoundException("\u0424\u0430\u0439\u043B \u043D\u0435 \u043D\u0430\u0439\u0434\u0435\u043D.", fullInputPath);

            string ext = Path.GetExtension(fullInputPath);
            string dir = Path.GetDirectoryName(fullInputPath);
            string nameNoExt = Path.GetFileNameWithoutExtension(fullInputPath);

            string sourceDocxPath = fullInputPath;
            string convertedTempPath = null;
            bool wasConverted = false;

            if (ConvertibleExtensions.Contains(ext))
            {
                convertedTempPath = Path.Combine(dir, nameNoExt + "_conv_" + Guid.NewGuid().ToString("N") + ".docx");
                Console.WriteLine("\u041A\u043E\u043D\u0432\u0435\u0440\u0442\u0430\u0446\u0438\u044F " + ext + " -> .docx \u0447\u0435\u0440\u0435\u0437 Microsoft Word...");
                ConvertToDocxWithWord(fullInputPath, convertedTempPath);
                sourceDocxPath = convertedTempPath;
                wasConverted = true;
            }
            else if (!string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("\u041D\u0435\u043F\u043E\u0434\u0434\u0435\u0440\u0436\u0438\u0432\u0430\u0435\u043C\u044B\u0439 \u0444\u043E\u0440\u043C\u0430\u0442: " + ext + " (\u043F\u043E\u0434\u0434\u0435\u0440\u0436\u0438\u0432\u0430\u044E\u0442\u0441\u044F .docx, .doc, .rtf, .odt)");
            }

            string outputPath = (inPlace && !wasConverted)
                ? fullInputPath
                : Path.Combine(dir, nameNoExt + (wasConverted ? ".docx" : "_fixed.docx"));

            if (wasConverted && inPlace && File.Exists(outputPath))
            {
                // Overwrite target .docx directly when --in-place is passed
            }
            else if (wasConverted && !inPlace && File.Exists(outputPath))
            {
                outputPath = Path.Combine(dir, nameNoExt + "_fixed.docx");
            }

            string tempPath = Path.Combine(dir, nameNoExt + "_tmp_" + Guid.NewGuid().ToString("N") + ".docx");
            int modifiedXmlParts = 0;

            try
            {
                using (var inputStream = new FileStream(sourceDocxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var inputZip = new ZipArchive(inputStream, ZipArchiveMode.Read))
                using (var outputStream = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (var outputZip = new ZipArchive(outputStream, ZipArchiveMode.Create))
                {
                    foreach (var entry in inputZip.Entries)
                    {
                        var newEntry = outputZip.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                        newEntry.LastWriteTime = entry.LastWriteTime;

                        if (ShouldProcessEntry(entry.FullName))
                        {
                            byte[] rawBytes;
                            using (var es = entry.Open())
                            using (var ms = new MemoryStream())
                            {
                                es.CopyTo(ms);
                                rawBytes = ms.ToArray();
                            }

                            byte[] updatedBytes;
                            bool modified = ProcessXmlBytes(rawBytes, rules, out updatedBytes);

                            using (var os = newEntry.Open())
                            {
                                if (modified)
                                {
                                    modifiedXmlParts++;
                                    os.Write(updatedBytes, 0, updatedBytes.Length);
                                }
                                else
                                {
                                    os.Write(rawBytes, 0, rawBytes.Length);
                                }
                            }
                        }
                        else
                        {
                            using (var es = entry.Open())
                            using (var os = newEntry.Open())
                            {
                                es.CopyTo(os);
                            }
                        }
                    }
                }

                if (File.Exists(outputPath))
                    File.Delete(outputPath);
                File.Move(tempPath, outputPath);
            }
            catch
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
                throw;
            }
            finally
            {
                if (convertedTempPath != null && File.Exists(convertedTempPath))
                {
                    try { File.Delete(convertedTempPath); } catch { }
                }
            }

            int total = 0;
            Console.WriteLine();
            Console.WriteLine("\u0413\u043E\u0442\u043E\u0432\u043E: " + outputPath);
            Console.WriteLine("\u0424\u0430\u0439\u043B \u043F\u0440\u0430\u0432\u0438\u043B: " + configPath);
            if (wasConverted)
                Console.WriteLine("\u0412\u044B\u043F\u043E\u043B\u043D\u0435\u043D\u0430 \u043A\u043E\u043D\u0432\u0435\u0440\u0442\u0430\u0446\u0438\u044F: " + ext + " -> .docx");
            Console.WriteLine("\u0418\u0437\u043C\u0435\u043D\u0435\u043D\u043E XML-\u0447\u0430\u0441\u0442\u0435\u0439: " + modifiedXmlParts);
            foreach (var r in rules)
            {
                total += r.Count;
                Console.WriteLine("  " + FormatRuleForDisplay(r) + " : " + r.Count);
            }
            Console.WriteLine("\u0412\u0441\u0435\u0433\u043E \u0437\u0430\u043C\u0435\u043D: " + total);
        }

        static bool ProcessXmlBytes(byte[] rawBytes, List<ReplaceRule> rules, out byte[] updatedBytes)
        {
            var doc = new XmlDocument();
            doc.PreserveWhitespace = true;
            using (var ms = new MemoryStream(rawBytes))
            {
                doc.Load(ms);
            }

            bool modified = false;

            var groups = new Dictionary<XmlNode, List<XmlElement>>();
            var ungrouped = new List<XmlElement>();

            foreach (XmlNode node in doc.GetElementsByTagName("*"))
            {
                if (!IsTextElement(node))
                    continue;

                XmlElement textEl = (XmlElement)node;
                XmlNode parent = textEl.ParentNode;
                XmlNode para = null;
                while (parent != null)
                {
                    if (IsParagraphElement(parent))
                    {
                        para = parent;
                        break;
                    }
                    parent = parent.ParentNode;
                }

                if (para != null)
                {
                    List<XmlElement> list;
                    if (!groups.TryGetValue(para, out list))
                    {
                        list = new List<XmlElement>();
                        groups[para] = list;
                    }
                    list.Add(textEl);
                }
                else
                {
                    ungrouped.Add(textEl);
                }
            }

            foreach (var list in groups.Values)
            {
                if (ApplyRulesToRunGroup(list, rules))
                    modified = true;
            }

            foreach (var el in ungrouped)
            {
                if (ApplyRulesToRunGroup(new List<XmlElement> { el }, rules))
                    modified = true;
            }

            if (!modified)
            {
                updatedBytes = null;
                return false;
            }

            var settings = new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                Indent = false,
                OmitXmlDeclaration = false
            };

            using (var outMs = new MemoryStream())
            {
                using (var writer = XmlWriter.Create(outMs, settings))
                {
                    doc.Save(writer);
                }
                updatedBytes = outMs.ToArray();
            }

            return true;
        }

        static bool ApplyRulesToRunGroup(List<XmlElement> elements, List<ReplaceRule> rules)
        {
            if (elements.Count == 0)
                return false;

            bool anyModified = false;

            var texts = new string[elements.Count];
            for (int i = 0; i < elements.Count; i++)
                texts[i] = elements[i].InnerText ?? string.Empty;

            foreach (var rule in rules)
            {
                if (rule.Find.Length == 0)
                    continue;

                var sb = new StringBuilder();
                var starts = new int[elements.Count];
                var lengths = new int[elements.Count];

                for (int i = 0; i < elements.Count; i++)
                {
                    starts[i] = sb.Length;
                    lengths[i] = texts[i].Length;
                    sb.Append(texts[i]);
                }

                string combined = sb.ToString();
                if (combined.Length < rule.Find.Length)
                    continue;

                var matches = new List<int>();
                int searchPos = 0;
                while (true)
                {
                    int idx = combined.IndexOf(rule.Find, searchPos, StringComparison.Ordinal);
                    if (idx < 0)
                        break;
                    matches.Add(idx);
                    searchPos = idx + rule.Find.Length;
                }

                if (matches.Count == 0)
                    continue;

                anyModified = true;
                rule.Count += matches.Count;

                // Apply matches from right to left so offsets stay valid
                for (int m = matches.Count - 1; m >= 0; m--)
                {
                    int matchStart = matches[m];
                    int matchEnd = matchStart + rule.Find.Length;
                    bool inserted = false;

                    for (int i = 0; i < elements.Count; i++)
                    {
                        int elStart = starts[i];
                        int elEnd = elStart + lengths[i];
                        if (elEnd <= matchStart || elStart >= matchEnd)
                            continue;

                        int localStart = Math.Max(0, matchStart - elStart);
                        int localEnd = Math.Min(lengths[i], matchEnd - elStart);

                        string before = texts[i].Substring(0, localStart);
                        string after = texts[i].Substring(localEnd);

                        if (!inserted)
                        {
                            texts[i] = before + rule.Replace + after;
                            inserted = true;
                        }
                        else
                        {
                            texts[i] = before + after;
                        }
                        lengths[i] = texts[i].Length;
                    }
                }
            }

            if (!anyModified)
                return false;

            for (int i = 0; i < elements.Count; i++)
            {
                string current = elements[i].InnerText ?? string.Empty;
                if (texts[i] != current)
                {
                    elements[i].InnerText = texts[i];
                    if (texts[i].Length > 0 && (char.IsWhiteSpace(texts[i][0]) || char.IsWhiteSpace(texts[i][texts[i].Length - 1])))
                    {
                        elements[i].SetAttribute("space", XmlNs, "preserve");
                    }
                }
            }

            return true;
        }
    }
}
