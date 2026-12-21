using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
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

    class ProcessResult
    {
        public string OutputPath;
        public string SourceExt;
        public bool WasConverted;
        public int ModifiedXmlParts;
        public int TotalReplacements;
        public int RemainingMatches;
        public bool Verified;
        public List<ReplaceRule> RulesSnapshot = new List<ReplaceRule>();
    }

    static class ReplacerCore
    {
        public const string WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        public const string DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        public const string XmlNs = "http://www.w3.org/XML/1998/namespace";
        public const string ConfigFileName = "replacements.txt";
        public const string ConfigFileNameEn = "replacements_en.txt";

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

        public static readonly HashSet<string> ConvertibleExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".doc",
            ".rtf",
            ".odt"
        };

        public static string DefaultConfigPath
        {
            get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileName); }
        }

        public static string DefaultConfigPathEn
        {
            get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ConfigFileNameEn); }
        }

        public static List<string> ExpandInputPaths(IEnumerable<string> rawPaths)
        {
            var result = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var raw in rawPaths)
            {
                if (string.IsNullOrWhiteSpace(raw))
                    continue;
                string cleaned = raw.Trim().Trim('"');
                if (Directory.Exists(cleaned))
                {
                    foreach (var file in Directory.GetFiles(cleaned, "*.*", SearchOption.AllDirectories))
                    {
                        string name = Path.GetFileName(file);
                        if (name.StartsWith("~$", StringComparison.Ordinal))
                            continue;
                        if (name.EndsWith("_fixed.docx", StringComparison.OrdinalIgnoreCase))
                            continue;
                        string ext = Path.GetExtension(file);
                        if (string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase) || ConvertibleExtensions.Contains(ext))
                        {
                            string full = Path.GetFullPath(file);
                            if (seen.Add(full))
                                result.Add(full);
                        }
                    }
                }
                else if (File.Exists(cleaned))
                {
                    string full = Path.GetFullPath(cleaned);
                    if (seen.Add(full))
                        result.Add(full);
                }
            }

            return result;
        }

        public static void EnsureDefaultConfig(string configPath, bool isEn = false)
        {
            if (File.Exists(configPath))
                return;

            string dir = Path.GetDirectoryName(Path.GetFullPath(configPath));
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            var sb = new StringBuilder();
            if (isEn)
            {
                sb.AppendLine("# Replacement rules for WordSymbolReplacer (English preset)");
                sb.AppendLine("# Format: find => replace");
                sb.AppendLine("# You can edit, remove, or add characters, words, or phrases.");
                sb.AppendLine("# Lines starting with # are comments.");
                sb.AppendLine("# Tokens: \\s = space, \\t = tab, \\nbsp = non-breaking space, \\shy = soft hyphen, \\\\ = backslash.");
                sb.AppendLine("#");
                sb.AppendLine("# Special character cheat sheet (copy & paste):");
                sb.AppendLine("#   Dashes & minus: — (em)  – (en)  ― (horiz. bar)  ‒ (figure)  − (minus)");
                sb.AppendLine("#   Quotes:         “ ” ‘ ’  « »  „");
                sb.AppendLine("#   Typography:     … (ellipsis)  • (bullet)  § (section)  °  ±  ×  © ® ™  ← →");
                sb.AppendLine("#   PDF ligatures:  ﬁ (fi)  ﬂ (fl)  ﬀ (ff)  ﬃ (ffi)  ﬄ (ffl)");
                sb.AppendLine("#   Invisible:      \\nbsp (non-breaking space)  \\shy (soft hyphen)");
                sb.AppendLine("#");
                sb.AppendLine("# Examples:");
                sb.AppendLine("#   \\s\\s => \\s");
                sb.AppendLine("#   delve into => explore");
                sb.AppendLine("#   unwanted phrase =>");
                sb.AppendLine();
                sb.AppendLine("--- => -");
                sb.AppendLine("— => -");
                sb.AppendLine("– => -");
                sb.AppendLine("“ => \"");
                sb.AppendLine("” => \"");
                sb.AppendLine("‘ => '");
                sb.AppendLine("’ => '");
                sb.AppendLine("… => ...");
                sb.AppendLine("ﬁ => fi");
                sb.AppendLine("ﬂ => fl");
                sb.AppendLine("ﬀ => ff");
                sb.AppendLine("ﬃ => ffi");
                sb.AppendLine("ﬄ => ffl");
                sb.AppendLine("\\nbsp => \\s");
                sb.AppendLine("\\shy =>");
            }
            else
            {
                sb.AppendLine("# Список замен для WordSymbolReplacer");
                sb.AppendLine("# Формат: что искать => на что менять");
                sb.AppendLine("# Можно менять, удалять и добавлять символы, слова или фразы.");
                sb.AppendLine("# Строки, начинающиеся с #, игнорируются.");
                sb.AppendLine("# Спецобозначения: \\s = пробел, \\t = табуляция, \\nbsp = неразрывный пробел, \\shy = мягкий перенос, \\\\ = обратный слэш.");
                sb.AppendLine("#");
                sb.AppendLine("# Шпаргалка по спецсимволам (можно просто копировать):");
                sb.AppendLine("#   Тире и минусы:  — (длинное)  – (среднее)  ― (горизонт. черта)  ‒ (цифровое)  − (минус)");
                sb.AppendLine("#   Кавычки:        « » (ёлочки)  „ “ ” (лапки / английские)  ‘ ’ (одиночные / апостроф)");
                sb.AppendLine("#   Типографика:    … (многоточие)  № (номер)  § (параграф)  • (точка-маркер)");
                sb.AppendLine("#   Прочие знаки:   ° (градус)  ± (плюс-минус)  × (умножить)  © ® ™  ← → (стрелки)");
                sb.AppendLine("#   Лигатуры (PDF): ﬁ (fi)  ﬂ (fl)  ﬀ (ff)  ﬃ (ffi)  ﬄ (ffl)");
                sb.AppendLine("#   Невидимые:      \\nbsp (неразрывный пробел)  \\shy (мягкий перенос)");
                sb.AppendLine("#");
                sb.AppendLine("# Примеры:");
                sb.AppendLine("#   … => ...");
                sb.AppendLine("#   “ => \"");
                sb.AppendLine("#   ” => \"");
                sb.AppendLine("#   ﬁ => fi");
                sb.AppendLine("#   ﬂ => fl");
                sb.AppendLine("#   \\nbsp => \\s");
                sb.AppendLine("#   \\shy =>");
                sb.AppendLine("#   т.д. => и так далее");
                sb.AppendLine("#   лишнее слово =>");
                sb.AppendLine("#   \\s\\s => \\s");
                sb.AppendLine();
                sb.AppendLine("--- => -");
                sb.AppendLine("— => -");
                sb.AppendLine("– => -");
                sb.AppendLine("« => \"");
                sb.AppendLine("» => \"");
                sb.AppendLine("ё => е");
                sb.AppendLine("Ё => Е");
                sb.AppendLine("ъ => ь");
                sb.AppendLine("Ъ => Ь");
            }

            File.WriteAllText(configPath, sb.ToString(), new UTF8Encoding(true));
        }

        public static List<ReplaceRule> LoadRules(string configPath)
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

        public static string FormatRuleForDisplay(ReplaceRule r)
        {
            string f = r.Find.Replace("\t", "\\t");
            string rep = r.Replace.Length == 0 ? "(удалить)" : "\"" + r.Replace.Replace("\t", "\\t") + "\"";
            return "\"" + f + "\" -> " + rep;
        }

        static string ConvertToDocxWithWord(string inputPath, string targetDocxPath)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException(
                    "Для автоматической конвертации " + Path.GetExtension(inputPath) +
                    " в .docx требуется установленный Microsoft Word.");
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
                    new object[] { inputPath, false, true }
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
            return !SkippedXmlNames.Contains(fileName);
        }

        static bool IsTextElement(XmlNode node)
        {
            return node != null &&
                   node.NodeType == XmlNodeType.Element &&
                   node.LocalName == "t" &&
                   (node.NamespaceURI == WordNs || node.NamespaceURI == DrawingNs);
        }

        static bool IsParagraphElement(XmlNode node)
        {
            return node != null &&
                   node.NodeType == XmlNodeType.Element &&
                   node.LocalName == "p" &&
                   (node.NamespaceURI == WordNs || node.NamespaceURI == DrawingNs);
        }

        public static ProcessResult ProcessFile(string inputPath, List<ReplaceRule> rulesTemplate, bool inPlace, bool verify)
        {
            string fullInputPath = Path.GetFullPath(inputPath);
            if (!File.Exists(fullInputPath))
                throw new FileNotFoundException("Файл не найден.", fullInputPath);

            var rules = new List<ReplaceRule>(rulesTemplate.Count);
            foreach (var r in rulesTemplate)
                rules.Add(new ReplaceRule(r.Find, r.Replace));

            string ext = Path.GetExtension(fullInputPath);
            string dir = Path.GetDirectoryName(fullInputPath);
            string nameNoExt = Path.GetFileNameWithoutExtension(fullInputPath);

            string sourceDocxPath = fullInputPath;
            string convertedTempPath = null;
            bool wasConverted = false;

            if (ConvertibleExtensions.Contains(ext))
            {
                convertedTempPath = Path.Combine(dir, nameNoExt + "_conv_" + Guid.NewGuid().ToString("N") + ".docx");
                ConvertToDocxWithWord(fullInputPath, convertedTempPath);
                sourceDocxPath = convertedTempPath;
                wasConverted = true;
            }
            else if (!string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Неподдерживаемый формат: " + ext + " (поддерживаются .docx, .doc, .rtf, .odt)");
            }

            string outputPath = (inPlace && !wasConverted)
                ? fullInputPath
                : Path.Combine(dir, nameNoExt + (wasConverted ? ".docx" : "_fixed.docx"));

            if (wasConverted && !inPlace && File.Exists(outputPath))
                outputPath = Path.Combine(dir, nameNoExt + "_fixed.docx");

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
            foreach (var r in rules)
                total += r.Count;

            var res = new ProcessResult
            {
                OutputPath = outputPath,
                SourceExt = ext,
                WasConverted = wasConverted,
                ModifiedXmlParts = modifiedXmlParts,
                TotalReplacements = total,
                RulesSnapshot = rules,
                Verified = verify
            };

            if (verify)
                res.RemainingMatches = CountRemainingMatches(outputPath, rules);

            return res;
        }

        static int CountRemainingMatches(string docxPath, List<ReplaceRule> rules)
        {
            int remaining = 0;
            using (var stream = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                foreach (var entry in zip.Entries)
                {
                    if (!ShouldProcessEntry(entry.FullName))
                        continue;

                    var doc = new XmlDocument();
                    doc.PreserveWhitespace = true;
                    using (var es = entry.Open())
                    {
                        doc.Load(es);
                    }

                    var groups = GroupTextElements(doc);
                    foreach (var list in groups)
                    {
                        var sb = new StringBuilder();
                        foreach (var el in list)
                            sb.Append(el.InnerText ?? string.Empty);
                        string combined = sb.ToString();

                        foreach (var rule in rules)
                        {
                            if (rule.Find.Length == 0)
                                continue;
                            if (rule.Replace.Length > 0 && rule.Replace.IndexOf(rule.Find, StringComparison.Ordinal) >= 0)
                                continue;

                            int pos = 0;
                            while (true)
                            {
                                int idx = combined.IndexOf(rule.Find, pos, StringComparison.Ordinal);
                                if (idx < 0)
                                    break;
                                remaining++;
                                pos = idx + rule.Find.Length;
                            }
                        }
                    }
                }
            }
            return remaining;
        }

        static List<List<XmlElement>> GroupTextElements(XmlDocument doc)
        {
            var groups = new Dictionary<XmlNode, List<XmlElement>>();
            var result = new List<List<XmlElement>>();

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
                        result.Add(list);
                    }
                    list.Add(textEl);
                }
                else
                {
                    result.Add(new List<XmlElement> { textEl });
                }
            }

            return result;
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
            foreach (var list in GroupTextElements(doc))
            {
                if (ApplyRulesToRunGroup(list, rules))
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

                // Repeat shrinking self-overlapping rules (e.g. "  " -> " ") so 3+ spaces collapse to 1
                int maxPasses = (rule.Replace.Length < rule.Find.Length && rule.Replace.Length > 0 &&
                                 rule.Find.IndexOf(rule.Replace, StringComparison.Ordinal) >= 0) ? 20 : 1;

                for (int pass = 0; pass < maxPasses; pass++)
                {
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
                        break;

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
                        break;

                    anyModified = true;
                    rule.Count += matches.Count;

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

    class MainForm : Form
    {
        readonly string _customConfigPath;
        readonly string[] _initialPaths;
        readonly Panel _dropPanel;
        readonly Label _lblDrop;
        readonly CheckBox _chkInPlace;
        readonly CheckBox _chkVerify;
        readonly Label _lblRules;
        readonly Label _lblReport;
        readonly Button _btnConfig;
        readonly Button _btnFiles;
        readonly Button _btnFolder;
        readonly Button _btnClear;
        readonly ComboBox _cmbLang;
        readonly TextBox _txtLog;
        bool _isEn;
        bool _busy;
        int _rulesCount;

        public MainForm(string customConfigPath, bool initialInPlace, string[] initialPaths)
        {
            _customConfigPath = customConfigPath;
            _initialPaths = initialPaths ?? new string[0];
            _isEn = !string.Equals(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName, "ru", StringComparison.OrdinalIgnoreCase);

            Text = "WordSymbolReplacer";
            ClientSize = new Size(540, 460);
            MinimumSize = new Size(460, 380);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9F);
            AllowDrop = true;
            DragEnter += OnDragEnter;
            DragDrop += OnDragDrop;

            _dropPanel = new Panel
            {
                Location = new Point(14, 14),
                Size = new Size(512, 118),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                BackColor = Color.FromArgb(245, 248, 255),
                BorderStyle = BorderStyle.FixedSingle,
                AllowDrop = true
            };
            _dropPanel.DragEnter += OnDragEnter;
            _dropPanel.DragDrop += OnDragDrop;

            _lblDrop = new Label
            {
                TextAlign = ContentAlignment.MiddleCenter,
                Location = new Point(10, 14),
                Size = new Size(490, 46),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = Color.FromArgb(35, 55, 95),
                Font = new Font("Segoe UI", 10F, FontStyle.Regular),
                AllowDrop = true
            };
            _lblDrop.DragEnter += OnDragEnter;
            _lblDrop.DragDrop += OnDragDrop;

            _btnFiles = new Button
            {
                Size = new Size(150, 32),
                Location = new Point(98, 70),
                Anchor = AnchorStyles.Top
            };
            _btnFiles.Click += OnChooseFiles;

            _btnFolder = new Button
            {
                Size = new Size(150, 32),
                Location = new Point(264, 70),
                Anchor = AnchorStyles.Top
            };
            _btnFolder.Click += OnChooseFolder;

            _dropPanel.Controls.Add(_lblDrop);
            _dropPanel.Controls.Add(_btnFiles);
            _dropPanel.Controls.Add(_btnFolder);

            _chkInPlace = new CheckBox
            {
                Location = new Point(16, 144),
                Size = new Size(508, 22),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Checked = initialInPlace
            };

            _chkVerify = new CheckBox
            {
                Location = new Point(16, 168),
                Size = new Size(340, 22),
                Checked = true
            };

            _lblRules = new Label
            {
                Location = new Point(16, 200),
                Size = new Size(330, 24),
                TextAlign = ContentAlignment.MiddleLeft,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };

            _btnConfig = new Button
            {
                Size = new Size(156, 28),
                Location = new Point(370, 197),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            _btnConfig.Click += OnOpenConfig;

            _lblReport = new Label
            {
                Location = new Point(16, 232),
                Size = new Size(140, 18)
            };

            _txtLog = new TextBox
            {
                Location = new Point(14, 254),
                Size = new Size(512, 158),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White,
                Font = new Font("Consolas", 9F)
            };

            _cmbLang = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Size = new Size(64, 24),
                Location = new Point(14, 422),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };
            _cmbLang.Items.AddRange(new object[] { "RU", "EN" });
            _cmbLang.SelectedIndex = _isEn ? 1 : 0;
            _cmbLang.SelectedIndexChanged += delegate
            {
                _isEn = _cmbLang.SelectedIndex == 1;
                RefreshRulesCount();
                ApplyLanguage();
            };

            _btnClear = new Button
            {
                Size = new Size(100, 28),
                Location = new Point(426, 420),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right
            };
            _btnClear.Click += delegate { _txtLog.Clear(); };

            Controls.Add(_dropPanel);
            Controls.Add(_chkInPlace);
            Controls.Add(_chkVerify);
            Controls.Add(_lblRules);
            Controls.Add(_btnConfig);
            Controls.Add(_lblReport);
            Controls.Add(_txtLog);
            Controls.Add(_cmbLang);
            Controls.Add(_btnClear);

            ApplyLanguage();

            Activated += delegate { RefreshRulesCount(); };
            Shown += delegate
            {
                RefreshRulesCount();
                if (_initialPaths.Length > 0)
                    StartProcessing(_initialPaths);
            };
        }

        string ActiveConfigPath
        {
            get
            {
                if (!string.IsNullOrEmpty(_customConfigPath))
                    return _customConfigPath;
                return _isEn ? ReplacerCore.DefaultConfigPathEn : ReplacerCore.DefaultConfigPath;
            }
        }

        string ActiveConfigName
        {
            get { return Path.GetFileName(ActiveConfigPath); }
        }

        string T(string ru, string en) { return _isEn ? en : ru; }

        void ApplyLanguage()
        {
            _lblDrop.Text = T(
                "Перетащите файлы (.docx, .doc, .rtf, .odt)\nили целую папку сюда",
                "Drag and drop files (.docx, .doc, .rtf, .odt)\nor an entire folder here");
            _btnFiles.Text = T("Выбрать файлы...", "Choose files...");
            _btnFolder.Text = T("Выбрать папку...", "Choose folder...");
            _chkInPlace.Text = T(
                "Перезаписывать исходный файл (иначе создаётся копия _fixed.docx)",
                "Overwrite original file (otherwise creates _fixed.docx copy)");
            _chkVerify.Text = T("Проверять файл после замены", "Verify file after replacement");
            _btnConfig.Text = T("Настроить замены", "Edit rules");
            _lblReport.Text = T("Отчёт:", "Report:");
            _btnClear.Text = T("Очистить", "Clear");
            _lblRules.Text = T("Правил в ", "Rules in ") + ActiveConfigName + ": " + _rulesCount;
        }

        void RefreshRulesCount()
        {
            try
            {
                string cfg = ActiveConfigPath;
                ReplacerCore.EnsureDefaultConfig(cfg, _isEn);
                _rulesCount = ReplacerCore.LoadRules(cfg).Count;
                _lblRules.Text = T("Правил в ", "Rules in ") + ActiveConfigName + ": " + _rulesCount;
            }
            catch (Exception ex)
            {
                _lblRules.Text = T("Ошибка чтения правил: ", "Error reading rules: ") + ex.Message;
            }
        }

        void OnOpenConfig(object sender, EventArgs e)
        {
            try
            {
                string cfg = ActiveConfigPath;
                ReplacerCore.EnsureDefaultConfig(cfg, _isEn);
                Process.Start("notepad.exe", "\"" + cfg + "\"");
            }
            catch (Exception ex)
            {
                AppendLog(T("Не удалось открыть Блокнот: ", "Failed to open Notepad: ") + ex.Message);
            }
        }

        void OnChooseFiles(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = T("Выберите документы Word", "Select Word documents");
                dlg.Filter = T(
                    "Документы Word (*.docx;*.doc;*.rtf;*.odt)|*.docx;*.doc;*.rtf;*.odt|Все файлы (*.*)|*.*",
                    "Word documents (*.docx;*.doc;*.rtf;*.odt)|*.docx;*.doc;*.rtf;*.odt|All files (*.*)|*.*");
                dlg.Multiselect = true;
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    StartProcessing(dlg.FileNames);
            }
        }

        void OnChooseFolder(object sender, EventArgs e)
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = T("Выберите папку с документами Word", "Select a folder with Word documents");
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    StartProcessing(new[] { dlg.SelectedPath });
            }
        }

        void OnDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
            else
                e.Effect = DragDropEffects.None;
        }

        void OnDragDrop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop))
                return;
            var items = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (items != null && items.Length > 0)
                StartProcessing(items);
        }

        void SetBusy(bool busy)
        {
            _busy = busy;
            _btnFiles.Enabled = !busy;
            _btnFolder.Enabled = !busy;
            _btnConfig.Enabled = !busy;
            _chkInPlace.Enabled = !busy;
            _chkVerify.Enabled = !busy;
            _cmbLang.Enabled = !busy;
            _dropPanel.BackColor = busy ? Color.FromArgb(240, 240, 240) : Color.FromArgb(245, 248, 255);
        }

        void AppendLog(string line)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action<string>(AppendLog), line);
                return;
            }
            _txtLog.AppendText(line + Environment.NewLine);
        }

        void StartProcessing(string[] rawPaths)
        {
            if (_busy)
            {
                AppendLog(T("Дождитесь завершения текущей обработки...", "Wait for the current task to finish..."));
                return;
            }

            List<string> files;
            try
            {
                files = ReplacerCore.ExpandInputPaths(rawPaths);
            }
            catch (Exception ex)
            {
                AppendLog(T("Ошибка чтения путей: ", "Error reading paths: ") + ex.Message);
                return;
            }

            if (files.Count == 0)
            {
                AppendLog(T("Подходящие файлы (.docx, .doc, .rtf, .odt) не найдены.", "No supported files (.docx, .doc, .rtf, .odt) found."));
                return;
            }

            List<ReplaceRule> rules;
            string activeCfg = ActiveConfigPath;
            string activeName = ActiveConfigName;
            try
            {
                ReplacerCore.EnsureDefaultConfig(activeCfg, _isEn);
                rules = ReplacerCore.LoadRules(activeCfg);
            }
            catch (Exception ex)
            {
                AppendLog(T("Ошибка чтения ", "Error reading ") + activeName + ": " + ex.Message);
                return;
            }

            if (rules.Count == 0)
            {
                AppendLog(T("В файле " + activeName + " нет ни одного правила.", "No rules found in " + activeName + "."));
                return;
            }

            bool inPlace = _chkInPlace.Checked;
            bool verify = _chkVerify.Checked;
            bool isEn = _isEn;

            SetBusy(true);
            AppendLog((isEn ? "Files found: " : "Найдено файлов: ") + files.Count);
            AppendLog("");

            ThreadPool.QueueUserWorkItem(delegate
            {
                int okCount = 0;
                int errCount = 0;
                int grandTotal = 0;

                foreach (var file in files)
                {
                    try
                    {
                        if (ReplacerCore.ConvertibleExtensions.Contains(Path.GetExtension(file)))
                            AppendLog((isEn ? "Converting " : "Конвертация ") + Path.GetFileName(file) + " -> .docx ...");

                        var res = ReplacerCore.ProcessFile(file, rules, inPlace, verify);
                        okCount++;
                        grandTotal += res.TotalReplacements;

                        var sb = new StringBuilder();
                        sb.AppendLine((isEn ? "Done: " : "Готово: ") + res.OutputPath);
                        if (res.WasConverted)
                            sb.AppendLine((isEn ? "  Converted: " : "  Конвертирован: ") + res.SourceExt + " -> .docx");
                        foreach (var r in res.RulesSnapshot)
                        {
                            if (r.Count > 0)
                                sb.AppendLine("  " + ReplacerCore.FormatRuleForDisplay(r) + " : " + r.Count);
                        }
                        sb.Append((isEn ? "  Total replacements: " : "  Всего замен: ") + res.TotalReplacements);
                        if (res.Verified)
                            sb.Append((isEn ? " | Remaining target matches: " : " | Осталось целевых: ") + res.RemainingMatches);
                        sb.AppendLine();
                        AppendLog(sb.ToString());
                    }
                    catch (Exception ex)
                    {
                        errCount++;
                        AppendLog((isEn ? "ERROR: " : "ОШИБКА: ") + file);
                        AppendLog("  " + ex.Message);
                        AppendLog("");
                    }
                }

                if (files.Count > 1)
                {
                    AppendLog((isEn
                        ? "Summary: succeeded " + okCount + ", errors " + errCount + ", total replacements: " + grandTotal
                        : "Итог: успешно " + okCount + ", ошибок " + errCount + ", всего замен: " + grandTotal)
                        + Environment.NewLine);
                }

                BeginInvoke(new Action(delegate
                {
                    SetBusy(false);
                    RefreshRulesCount();
                }));
            });
        }
    }

    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            bool inPlace = false;
            bool noGui = false;
            string customConfig = null;
            var paths = new List<string>();

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i];
                if (string.Equals(arg, "--in-place", StringComparison.OrdinalIgnoreCase))
                    inPlace = true;
                else if (string.Equals(arg, "--no-gui", StringComparison.OrdinalIgnoreCase))
                    noGui = true;
                else if (string.Equals(arg, "--config", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                    customConfig = args[++i].Trim().Trim('"');
                else if (!string.IsNullOrWhiteSpace(arg))
                    paths.Add(arg.Trim().Trim('"'));
            }

            string resolvedCustomConfig = string.IsNullOrEmpty(customConfig)
                ? null
                : Path.GetFullPath(customConfig);

            if (noGui)
            {
                string cliConfig = resolvedCustomConfig ?? ReplacerCore.DefaultConfigPath;
                ReplacerCore.EnsureDefaultConfig(cliConfig, false);
                return RunCli(cliConfig, inPlace, paths);
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(resolvedCustomConfig, inPlace, paths.ToArray()));
            return 0;
        }

        static int RunCli(string configPath, bool inPlace, List<string> rawPaths)
        {
            var files = ReplacerCore.ExpandInputPaths(rawPaths);
            if (files.Count == 0)
                return 1;

            var rules = ReplacerCore.LoadRules(configPath);
            if (rules.Count == 0)
                return 1;

            var report = new StringBuilder();
            int exitCode = 0;
            foreach (var file in files)
            {
                try
                {
                    var res = ReplacerCore.ProcessFile(file, rules, inPlace, true);
                    report.AppendLine("OK: " + res.OutputPath + " | total=" + res.TotalReplacements + " | remaining=" + res.RemainingMatches);
                }
                catch (Exception ex)
                {
                    report.AppendLine("ERR: " + file + " | " + ex.Message);
                    exitCode = 1;
                }
            }

            File.WriteAllText(Path.Combine(Path.GetTempPath(), "wsr_cli_report.txt"), report.ToString(), Encoding.UTF8);
            return exitCode;
        }
    }
}
