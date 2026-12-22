using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using Microsoft.VisualBasic.FileIO;

namespace RuiyunManager
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            string initial = (args != null && args.Length > 0) ? args[0] : "";
            Application.Run(new MainForm(initial));
        }
    }

    public class FileEntry
    {
        public string FullPath;
        public string Name;
        public string Folder;
        public long Size;
        public DateTime Modified;
        public int Depth;
        public string Hash;
        public bool IsKeep;
        public bool IsRecommendedDelete;
        public int GroupId;
    }

    public class DupGroup
    {
        public int Id;
        public long Size;
        public List<FileEntry> Files = new List<FileEntry>();
        public FileEntry Keep;
    }

    public class FolderRec
    {
        public string Path;
        public string Name;
        public long TotalSize;
        public int FileCount;
        public DateTime Modified;
        public int Score;
        public bool IsRecommendedDelete;
        public List<FileEntry> Files = new List<FileEntry>();
    }

    public class ScanResult
    {
        public List<FileEntry> AllFiles = new List<FileEntry>();
        public List<DupGroup> Groups = new List<DupGroup>();
        public List<FolderRec> Folders = new List<FolderRec>();
    }

    /// <summary>批量重命名文档时可组合的附加命名选项。</summary>
    public class DocRenameOptions
    {
        public bool UsePrefix;
        public string Prefix = "";
        public bool UseSuffix;
        public string Suffix = "";
        public bool UseDate;
        public bool UseFolderName;
        public bool UseNumber;
    }

    /// <summary>批量重命名中的单个文档项。</summary>
    public class DocRenameItem
    {
        public string Folder;
        public string OldPath;
        public string OldName;
        public string Title;
        public string DateKey = "";
        public string NewName;
        public string TargetPath;
        public string Note;
        public bool CanRename;
        public bool IsNaturalName;
        public bool IsTraditionalName;
        public bool IsNumericSequenceName;
        public int NumericSequence;
        public bool AutoNumbered;
        public bool TitleFromAi;

        public bool DefaultSelected
        {
            get { return CanRename && (!IsNaturalName || IsTraditionalName || IsNumericSequenceName); }
        }
    }

    public class BatchPlan
    {
        public string Root;
        public bool IncludeSub;
        public List<DocRenameItem> Items = new List<DocRenameItem>();
        public List<string> Warnings = new List<string>();
        public int TotalDocuments;
        public int RenamableCount;
        public int SkippedCount;
    }

    public class BatchRenameResult
    {
        public bool Success;
        public string Error = "";
        public List<KeyValuePair<string, string>> Renamed = new List<KeyValuePair<string, string>>();
    }

    public class EmptyFolderItem
    {
        public string FullPath;
        public string RelativePath;
        public int Depth;
        public DateTime Modified;
        public string Note;
    }

    public class EmptyFolderPlan
    {
        public string Root;
        public List<EmptyFolderItem> Items = new List<EmptyFolderItem>();
        public int ScannedDirectoryCount;
    }

    public class EmptyFolderDeleteResult
    {
        public bool Success;
        public string Error = "";
        public List<string> Deleted = new List<string>();
        public List<string> Failed = new List<string>();
    }

    /// <summary>读取文档标题并把文件夹内的文档重命名为“标题+原后缀”。</summary>
    public static class DocumentBatchRenamer
    {
        private static readonly HashSet<string> DocExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".docx", ".docm", ".doc", ".dotx", ".dot",
            ".xlsx", ".xlsm", ".xls", ".et",
            ".pptx", ".pptm", ".ppt", ".dps",
            ".pdf", ".txt", ".md", ".markdown", ".rtf",
            ".odt", ".ods", ".odp", ".wps", ".csv"
        };

        private static readonly HashSet<char> InvalidNameChars = new HashSet<char>(Path.GetInvalidFileNameChars());

        public static bool IsSupportedDocument(string path)
        {
            return DocExts.Contains(Path.GetExtension(path));
        }

        /// <summary>把繁体中文转换为简体中文；转换失败时返回原文。</summary>
        public static string ToSimplifiedChinese(string text)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";
            try
            {
                return Microsoft.VisualBasic.Strings.StrConv(text, Microsoft.VisualBasic.VbStrConv.SimplifiedChinese, 2052);
            }
            catch
            {
                return text;
            }
        }

        /// <summary>判断文本中是否包含繁体中文（以转换后是否发生变化为准）。</summary>
        public static bool ContainsTraditionalChinese(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            string simplified = ToSimplifiedChinese(text);
            return !string.Equals(simplified, text, StringComparison.Ordinal);
        }

        private static bool IsDigitsOnly(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch < '0' || ch > '9') return false;
            }
            return true;
        }

        private static string GetFolderNameForNumeric(string folder)
        {
            string dir = folder ?? "";
            dir = dir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string folderName = "";
            try { folderName = SanitizeTitle(Path.GetFileName(dir)); }
            catch { folderName = ""; }
            return folderName.Length > 0 ? folderName : "文件夹";
        }

        private static void EnsureDir(string dir, bool includeSub, List<string> files, List<string> warnings, CancellationToken ct)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(dir);
            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                string cur = stack.Pop();
                string[] fs = null;
                try { fs = Directory.GetFiles(cur); }
                catch (Exception ex)
                {
                    if (warnings.Count < 20) warnings.Add("无法访问文件夹：" + cur + "（" + ex.Message + "）");
                }
                if (fs != null)
                {
                    foreach (string f in fs)
                    {
                        ct.ThrowIfCancellationRequested();
                        string name = Path.GetFileName(f);
                        if (name.StartsWith("~$") || name.StartsWith("~ruing_")) continue;
                        if (!IsSupportedDocument(f)) continue;
                        FileAttributes attr;
                        try { attr = File.GetAttributes(f); }
                        catch { continue; }
                        if ((attr & FileAttributes.System) != 0 || (attr & FileAttributes.Hidden) != 0) continue;
                        files.Add(f);
                    }
                }
                if (!includeSub) continue;
                string[] dirs = null;
                try { dirs = Directory.GetDirectories(cur); }
                catch { dirs = null; }
                if (dirs == null) continue;
                foreach (string d in dirs)
                {
                    try
                    {
                        FileAttributes da = File.GetAttributes(d);
                        if ((da & FileAttributes.ReparsePoint) != 0) continue;
                        if ((da & FileAttributes.System) != 0) continue;
                        stack.Push(d);
                    }
                    catch { }
                }
            }
        }

        private static readonly Regex PlaceholderCompactRegex = new Regex(
            @"^(?:(?:新建|未命名|无标题|副本|复制).*" +
            @"|(?:microsoft)?(?:word|excel|powerpoint|wps)?(?:文档|表格|工作表|工作簿|演示文稿|幻灯片)\d*" +
            @"|(?:untitled|document|doc|file|presentation|slide|slides|sheet|sheets|workbook|worksheet|spreadsheet|microsoftword|microsoftexcel|microsoftpowerpoint|scan|scanned|image|photo|picture|newdocument)\d*" +
            @"|(?:report|proposal|project|plan|resume|minutes|notes?|memo|letter|form|template|sample|demo|test|homework|assignment)\d*)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly HashSet<string> GenericLatinTitleWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "the", "and", "for", "with", "from", "this", "that", "into", "onto", "of", "to", "in", "on", "at", "by", "or", "an", "a",
            "my", "our", "your", "new", "old", "copy", "final", "draft", "version", "ver", "rev", "revision", "edited", "edit", "update",
            "updated", "latest", "temp", "tmp", "test", "tests", "sample", "samples", "demo",
            "document", "documents", "doc", "docs", "file", "files", "untitled", "microsoft", "word", "excel", "powerpoint", "wps",
            "sheet", "sheets", "workbook", "worksheet", "spreadsheet", "presentation", "slide", "slides", "scan", "scanned", "image", "photo", "picture"
        };

        /// <summary>
        /// 判断文档文件名（不含扩展名）本身是否已经是符合语法的自然语言标题。
        /// 若是，则在批量重命名列表里默认不勾选、不推荐重命名，但允许用户手动勾选后重命名；默认式、占位式、纯编号、哈希/时间戳等名称返回 false。
        /// </summary>
        public static bool IsNaturalLanguageFileName(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return false;
            string ext = Path.GetExtension(fileName);
            string baseName = (ext.Length > 0 ? fileName.Substring(0, fileName.Length - ext.Length) : fileName).Trim();
            if (baseName.Length < 2) return false;

            string compact = Regex.Replace(baseName.ToLowerInvariant(), @"[^\p{L}\p{Nd}]+", "");
            if (compact.Length == 0) return false;
            if (PlaceholderCompactRegex.IsMatch(compact)) return false;

            // 副本/版本尾标、括号编号等，属于需要整理的命名
            if (Regex.IsMatch(baseName, @"(?i)(副本|复制|copy|最终版|最终稿|修改版|最新版|定稿|final|draft)\s*[\(（\-_ ]*\d*[\)）]?\s*$")) return false;
            if (Regex.IsMatch(baseName, @"[\(（]\s*\d+\s*[\)）]\s*$")) return false;

            // 纯数字、日期、时间戳、UUID、哈希或无明显自然语言结构的随机字母数字串
            if (Regex.IsMatch(baseName, @"^[\d\s\-_./\\年月日号:：]+$")) return false;
            if (Regex.IsMatch(baseName, @"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")) return false;
            if (Regex.IsMatch(compact, @"^[a-f0-9]{16,}$")) return false;
            if (Regex.IsMatch(compact, @"^[a-z0-9]{8,}$")
                && Regex.IsMatch(compact, @"\d") && Regex.IsMatch(compact, @"[a-z]")
                && baseName.IndexOf(' ') < 0 && baseName.IndexOf('_') < 0 && baseName.IndexOf('-') < 0)
                return false;

            int cjkCount = 0;
            int latinLetters = 0;
            foreach (char ch in baseName)
            {
                if (ch >= '\u4e00' && ch <= '\u9fff') cjkCount++;
                else if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z')) latinLetters++;
            }

            // 中文自然语言：至少 3 个汉字；或“2 个汉字 + 英文词”的混合短语
            if (cjkCount >= 3) return true;
            if (cjkCount >= 2 && Regex.IsMatch(baseName, @"[A-Za-z]{2,}")) return true;

            // 英文自然语言：拆出有意义的英文单词，排除占位词后至少有两个实词，或一个较长的实词
            if (latinLetters == 0) return false;
            string spaced = Regex.Replace(baseName, @"(?<=[a-z])(?=[A-Z])", " ");
            MatchCollection matches = Regex.Matches(spaced, @"[A-Za-z]{2,}");
            List<string> contentWords = new List<string>();
            foreach (Match m in matches)
            {
                string w = m.Value.ToLowerInvariant();
                if (!GenericLatinTitleWords.Contains(w)) contentWords.Add(w);
            }
            if (contentWords.Count >= 2) return true;
            if (contentWords.Count == 1 && contentWords[0].Length >= 5 && Regex.IsMatch(contentWords[0], @"[aeiouy]")) return true;
            return false;
        }

        public static BatchPlan BuildPlan(string root, bool includeSub, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            return BuildPlan(root, includeSub, new DocRenameOptions(), status, progress, ct);
        }

        /// <summary>按文档标题和所选附加选项（前缀、后缀、所在文件夹、数字序列）组合新文件名。</summary>
        private static string BuildDocBaseName(DocRenameItem item, DocRenameOptions options, int sequence)
        {
            // 数字文件名且同目录存在相同位数数字名文档：按顺序重命名为“文件夹_001”格式
            if (item != null && item.IsNumericSequenceName)
            {
                string folderPart = GetFolderNameForNumeric(item.Folder);
                int seq = item.NumericSequence > 0 ? item.NumericSequence : 1;
                return folderPart + "_" + seq.ToString("D3", CultureInfo.InvariantCulture);
            }
            List<string> parts = new List<string>();
            if (options != null && options.UsePrefix)
            {
                string prefix = SanitizeTitle(options.Prefix);
                if (prefix.Length > 0) parts.Add(prefix);
            }
            parts.Add(item.Title);
            if (options != null && options.UseDate && !string.IsNullOrEmpty(item.DateKey))
                parts.Add(item.DateKey);
            if (options != null && options.UseSuffix)
            {
                string suffix = SanitizeTitle(options.Suffix);
                if (suffix.Length > 0) parts.Add(suffix);
            }
            if (options != null && options.UseFolderName)
            {
                string dir = item.Folder ?? "";
                dir = dir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string folderName = "";
                try { folderName = SanitizeTitle(Path.GetFileName(dir)); }
                catch { folderName = ""; }
                if (folderName.Length > 0) parts.Add(folderName);
            }
            string combined = string.Join("_", parts.ToArray());
            if (options != null && options.UseNumber && sequence > 0)
                combined += FormatSequenceNumber(sequence);
            if (combined.Length > 180) combined = combined.Substring(0, 180).TrimEnd(' ', '.', '_');
            if (combined.Length == 0) combined = "未命名文档";
            return combined;
        }

        /// <summary>统一生成四位序列标记：-001、-002、-003……</summary>
        public static string FormatSequenceNumber(int sequence)
        {
            return "-" + sequence.ToString("D3", CultureInfo.InvariantCulture);
        }

        public static BatchPlan BuildPlan(string root, bool includeSub, DocRenameOptions options, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            BatchPlan plan = new BatchPlan();
            plan.Root = root;
            plan.IncludeSub = includeSub;
            if (status != null) status.Report("正在查找文档…");
            List<string> files = new List<string>();
            EnsureDir(root, includeSub, files, plan.Warnings, ct);
            files.Sort(StringComparer.OrdinalIgnoreCase);
            plan.TotalDocuments = files.Count;
            if (files.Count == 0)
            {
                if (progress != null) progress.Report(100);
                return plan;
            }

            // 预先统计同目录下纯数字文件名：同一文件夹内存在位数相同的数字名文档时，才按顺序重命名
            Dictionary<string, List<string>> numericByFolder = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (string f in files)
            {
                string stem = Path.GetFileNameWithoutExtension(f).Trim();
                if (!IsDigitsOnly(stem)) continue;
                string fol = Path.GetDirectoryName(f) ?? "";
                List<string> numericList;
                if (!numericByFolder.TryGetValue(fol, out numericList))
                {
                    numericList = new List<string>();
                    numericByFolder[fol] = numericList;
                }
                numericList.Add(f);
            }

            Dictionary<string, int> numericSeqByPath = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, List<string>> kv in numericByFolder)
            {
                Dictionary<int, int> lengthCounts = new Dictionary<int, int>();
                foreach (string f in kv.Value)
                {
                    int len = Path.GetFileNameWithoutExtension(f).Trim().Length;
                    int count;
                    lengthCounts.TryGetValue(len, out count);
                    lengthCounts[len] = count + 1;
                }
                List<string> eligible = new List<string>();
                foreach (string f in kv.Value)
                {
                    int len = Path.GetFileNameWithoutExtension(f).Trim().Length;
                    if (lengthCounts[len] >= 2) eligible.Add(f);
                }
                eligible.Sort(delegate(string x, string y)
                {
                    string sx = Path.GetFileNameWithoutExtension(x).Trim();
                    string sy = Path.GetFileNameWithoutExtension(y).Trim();
                    int c = sx.Length.CompareTo(sy.Length);
                    if (c != 0) return c;
                    c = string.CompareOrdinal(sx, sy);
                    if (c != 0) return c;
                    return string.Compare(Path.GetFileName(x), Path.GetFileName(y), StringComparison.OrdinalIgnoreCase);
                });
                for (int i = 0; i < eligible.Count; i++) numericSeqByPath[eligible[i]] = i + 1;
            }

            for (int i = 0; i < files.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                string path = files[i];
                string name = Path.GetFileName(path);
                if (status != null)
                    status.Report(string.Format("正在读取文档标题（{0}/{1}）：{2}", i + 1, files.Count, name));

                DocRenameItem item = new DocRenameItem();
                item.OldPath = path;
                item.OldName = name;
                item.Folder = Path.GetDirectoryName(path);
                try
                {
                    DateTime docDate = File.GetLastWriteTime(path);
                    if (docDate != DateTime.MinValue && docDate.Year >= 1900 && docDate.Year <= 2200)
                        item.DateKey = docDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
                }
                catch { item.DateKey = ""; }
                item.IsNaturalName = IsNaturalLanguageFileName(name);
                string originalStem = Path.GetFileNameWithoutExtension(name);
                string simplifiedStem = ToSimplifiedChinese(originalStem);
                string simplifiedStemName = SanitizeTitle(simplifiedStem);
                item.IsTraditionalName = simplifiedStemName.Length > 0 && !string.Equals(simplifiedStem, originalStem, StringComparison.Ordinal);
                int numericSeq = 0;
                item.IsNumericSequenceName = numericSeqByPath.TryGetValue(path, out numericSeq);
                if (item.IsNumericSequenceName) item.NumericSequence = numericSeq;

                string title = "";
                string reason = "";
                bool aiTitle = false;
                try
                {
                    bool ok = TryGetTitle(path, out title, out reason, out aiTitle);
                    if ((!ok || title.Length == 0) && !item.IsTraditionalName && !item.IsNumericSequenceName)
                    {
                        item.CanRename = false;
                        item.Note = "跳过：" + (reason.Length > 0 ? reason : "未识别到文档标题");
                        plan.Items.Add(item);
                        if (progress != null) progress.Report((int)((i + 1) * 90L / files.Count));
                        continue;
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (!item.IsTraditionalName && !item.IsNumericSequenceName)
                    {
                        item.CanRename = false;
                        item.Note = "跳过：读取失败（" + ex.Message + "）";
                        plan.Items.Add(item);
                        if (progress != null) progress.Report((int)((i + 1) * 90L / files.Count));
                        continue;
                    }
                    title = "";
                    aiTitle = false;
                }

                // 数字文件名且同目录存在相同位数数字名文档时，使用“文件夹_3位序号”命名
                if (item.IsNumericSequenceName)
                {
                    title = GetFolderNameForNumeric(item.Folder);
                    aiTitle = false;
                }
                else if (item.IsTraditionalName)
                {
                    // 文档名称为繁体中文时，直接把文件名（不含扩展名）转为简体中文作为新名称
                    title = simplifiedStemName;
                    aiTitle = false;
                }
                else
                {
                    string simplifiedTitle = ToSimplifiedChinese(title);
                    if (simplifiedTitle.Length > 0) title = SanitizeTitle(simplifiedTitle);
                }

                item.Title = title;
                item.TitleFromAi = aiTitle;
                string ext = Path.GetExtension(name);
                item.CanRename = true;
                item.NewName = title + ext;
                if (item.IsNumericSequenceName)
                    item.Note = "数字文件名，将按顺序重命名为“" + title + "_" + item.NumericSequence.ToString("D3", CultureInfo.InvariantCulture) + "”";
                else if (item.IsTraditionalName)
                    item.Note = "文档名称为繁体中文，将重命名为简体中文";
                else if (item.IsNaturalName)
                    item.Note = aiTitle ? "AI 已根据正文生成标题；文件名已是自然语言标题，默认不勾选（可手动勾选）" : "文件名已是自然语言标题，默认不勾选（可手动勾选）";
                else
                    item.Note = aiTitle ? "将重命名（AI 根据正文生成标题）" : "将重命名";
                plan.Items.Add(item);
                if (progress != null) progress.Report((int)((i + 1) * 90L / files.Count));
            }

            // 按文件夹解决重名冲突（包含文件夹内原有文件、目录名以及同批重命名的目标名）
            IEnumerable<IGrouping<string, DocRenameItem>> groups = plan.Items.GroupBy(delegate(DocRenameItem x) { return x.Folder; }, StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, DocRenameItem> grp in groups)
            {
                ct.ThrowIfCancellationRequested();
                string folder = grp.Key;
                List<DocRenameItem> cands = grp.Where(delegate(DocRenameItem x) { return x.CanRename; })
                                               .OrderBy(delegate(DocRenameItem x) { return x.OldName; }, StringComparer.OrdinalIgnoreCase).ToList();
                if (cands.Count == 0) continue;

                HashSet<string> reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                try
                {
                    foreach (string entry in Directory.GetFileSystemEntries(folder))
                        reserved.Add(Path.GetFileName(entry));
                }
                catch { }
                foreach (DocRenameItem it in cands) reserved.Remove(it.OldName);

                int sequence = 0;
                foreach (DocRenameItem it in cands)
                {
                    sequence++;
                    string ext = Path.GetExtension(it.OldName);
                    string baseTitle = BuildDocBaseName(it, options, sequence);
                    string candidate = baseTitle + ext;
                    int n = 2;
                    while (reserved.Contains(candidate))
                    {
                        candidate = baseTitle + " (" + n.ToString() + ")" + ext;
                        n++;
                        if (n > 9999) break;
                    }
                    it.NewName = candidate;
                    it.TargetPath = Path.Combine(folder, candidate);
                    if (candidate != baseTitle + ext)
                    {
                        it.AutoNumbered = true;
                        if (it.IsNumericSequenceName)
                            it.Note = "数字文件名，按“文件夹_3位序号”顺序重命名（重名，自动编号）";
                        else if (it.IsTraditionalName)
                            it.Note = "文档名称为繁体中文，将重命名为简体中文（重名，自动编号）";
                        else if (it.IsNaturalName)
                            it.Note = "文件名已是自然语言标题，默认不勾选（重名时将自动编号）";
                        else
                            it.Note = it.TitleFromAi ? "将重命名（AI 根据正文生成标题，重名自动编号）" : "将重命名（重名，自动编号）";
                    }
                    reserved.Add(candidate);
                    if (string.Equals(it.NewName, it.OldName, StringComparison.Ordinal))
                    {
                        it.CanRename = false;
                        it.Note = "跳过：无需修改";
                    }
                }
            }

            plan.RenamableCount = plan.Items.Count(delegate(DocRenameItem x) { return x.DefaultSelected; });
            plan.SkippedCount = plan.TotalDocuments - plan.RenamableCount;
            if (progress != null) progress.Report(100);
            if (status != null) status.Report(string.Format("文档标题识别完成：共 {0} 个文档，可重命名 {1} 个。", plan.TotalDocuments, plan.RenamableCount));
            return plan;
        }

        /// <summary>两阶段重命名：先全部改为同目录临时名，再改为目标名；全部失败时尽力回滚，避免半途而废。</summary>
        public static BatchRenameResult Execute(List<DocRenameItem> items)
        {
            BatchRenameResult result = new BatchRenameResult();
            List<DocRenameItem> work = new List<DocRenameItem>();
            foreach (DocRenameItem it in items)
            {
                if (it == null || !it.CanRename) continue;
                if (!File.Exists(it.OldPath)) continue;
                work.Add(it);
            }
            if (work.Count == 0) { result.Success = true; return result; }

            Dictionary<string, string> temps = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (DocRenameItem it in work)
                {
                    string tmp = Path.Combine(it.Folder, "~ruing_doc_" + Guid.NewGuid().ToString("N") + ".tmp");
                    File.Move(it.OldPath, tmp);
                    temps[it.OldPath] = tmp;
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                foreach (KeyValuePair<string, string> kv in temps)
                {
                    try { if (File.Exists(kv.Value)) File.Move(kv.Value, kv.Key); }
                    catch { ok = false; }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            List<DocRenameItem> done = new List<DocRenameItem>();
            try
            {
                foreach (DocRenameItem it in work)
                {
                    string tmp = temps[it.OldPath];
                    File.Move(tmp, it.TargetPath);
                    done.Add(it);
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                for (int i = done.Count - 1; i >= 0; i--)
                {
                    DocRenameItem d = done[i];
                    try { File.Move(d.TargetPath, temps[d.OldPath]); }
                    catch { ok = false; }
                }
                for (int i = work.Count - 1; i >= 0; i--)
                {
                    DocRenameItem w = work[i];
                    string tmp;
                    if (temps.TryGetValue(w.OldPath, out tmp))
                    {
                        try { if (File.Exists(tmp)) File.Move(tmp, w.OldPath); }
                        catch { ok = false; }
                    }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            result.Success = true;
            foreach (DocRenameItem it in work)
            {
                result.Renamed.Add(new KeyValuePair<string, string>(it.OldPath, it.TargetPath));
            }
            return result;
        }

        /// <summary>把原始标题清理成合法的 Windows 文件名。</summary>
        public static string SanitizeTitle(string raw)
        {
            if (raw == null) return "";
            StringBuilder sb = new StringBuilder();
            bool lastSpace = false;
            foreach (char ch0 in raw)
            {
                char ch = ch0;
                if (ch == '\uFEFF' || ch == '\u200B' || ch == '\u200E' || ch == '\u200F') continue;
                if (char.IsControl(ch) || ch == '\r' || ch == '\n' || ch == '\t') ch = ' ';
                if (char.IsWhiteSpace(ch))
                {
                    if (!lastSpace && sb.Length > 0) sb.Append(' ');
                    lastSpace = true;
                }
                else
                {
                    lastSpace = false;
                    if (InvalidNameChars.Contains(ch)) sb.Append('_');
                    else sb.Append(ch);
                }
            }
            string s = sb.ToString().Trim();
            s = s.TrimEnd('.', ' ');
            if (s.Length == 0 || s == "." || s == "..") return "";
            if (s.Length > 120) s = s.Substring(0, 120).TrimEnd('.', ' ');
            if (IsReservedDeviceName(s)) s = "_" + s;
            return s;
        }

        private static bool IsReservedDeviceName(string s)
        {
            string baseName = s;
            int dot = baseName.IndexOf('.');
            if (dot >= 0) baseName = baseName.Substring(0, dot);
            baseName = baseName.Trim().ToUpperInvariant();
            if (baseName == "CON" || baseName == "PRN" || baseName == "AUX" || baseName == "NUL") return true;
            if (baseName.Length == 4 && (baseName.StartsWith("COM") || baseName.StartsWith("LPT")))
            {
                char d = baseName[3];
                if (d >= '1' && d <= '9') return true;
            }
            return false;
        }

        public static bool TryGetTitle(string path, out string title, out string reason)
        {
            bool aiGenerated;
            return TryGetTitle(path, out title, out reason, out aiGenerated);
        }

        public static bool TryGetTitle(string path, out string title, out string reason, out bool aiGenerated)
        {
            title = "";
            reason = "";
            aiGenerated = false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            string raw = "";
            string bodyText = "";
            bool explicitTitle = false;
            try
            {
                switch (ext)
                {
                    case ".docx":
                    case ".docm":
                    case ".dotx":
                        raw = GetDocxTitleAndBody(path, out explicitTitle, out bodyText);
                        break;
                    case ".xlsx":
                    case ".xlsm":
                        raw = GetOoxmlCoreTitle(path);
                        if (string.IsNullOrEmpty(raw)) raw = GetFirstXmlTextFromZip(path, "xl/sharedStrings.xml", "t");
                        if (string.IsNullOrEmpty(raw)) raw = GetFirstXmlTextFromZip(path, "xl/worksheets/sheet1.xml", "t");
                        explicitTitle = raw.Trim().Length > 0;
                        break;
                    case ".pptx":
                    case ".pptm":
                        raw = GetOoxmlCoreTitle(path);
                        if (string.IsNullOrEmpty(raw)) raw = GetFirstXmlTextFromZip(path, "ppt/slides/slide1.xml", "t");
                        explicitTitle = raw.Trim().Length > 0;
                        break;
                    case ".odt":
                    case ".ods":
                    case ".odp":
                        raw = GetOdtTitleAndBody(path, out explicitTitle, out bodyText);
                        break;
                    case ".pdf":
                        raw = ExtractPdfTitle(path);
                        explicitTitle = raw.Trim().Length > 0;
                        break;
                    case ".txt":
                    case ".md":
                    case ".markdown":
                        bool mdHeading = false;
                        raw = ReadPlainTextTitleAndBody(path, ext, out mdHeading, out bodyText);
                        explicitTitle = mdHeading;
                        break;
                    case ".csv":
                        raw = ReadFirstTextLine(path, ext);
                        explicitTitle = raw.Trim().Length > 0;
                        break;
                    case ".rtf":
                        bodyText = ExtractRtfBodyText(path);
                        raw = GetFirstNonEmptyLine(bodyText);
                        break;
                    default:
                        raw = GetShellDocumentTitle(path);
                        explicitTitle = raw.Trim().Length > 0;
                        break;
                }

                if (string.IsNullOrWhiteSpace(raw) && ext != ".txt" && ext != ".md" && ext != ".markdown" && ext != ".csv" && ext != ".rtf")
                {
                    // 对旧版 Office 文档或未写入元数据的 PDF，再尝试通过 Windows 外壳读取“标题”属性
                    raw = GetShellDocumentTitle(path);
                    if (raw.Trim().Length > 0) explicitTitle = true;
                }
            }
            catch (Exception ex)
            {
                reason = "读取标题失败：" + ex.Message;
                return false;
            }

            // 文档没有标题（首段为连续正文段落，或完全没有标题信息）时，通过内置智能算法从正文生成标题
            bool needAiTitle = false;
            if (string.IsNullOrWhiteSpace(raw))
            {
                needAiTitle = !string.IsNullOrWhiteSpace(bodyText);
            }
            else if (!explicitTitle && IsParagraphWithoutTitle(raw, bodyText))
            {
                needAiTitle = true;
            }

            if (needAiTitle && !string.IsNullOrWhiteSpace(bodyText))
            {
                string generated = GenerateAiTitle(bodyText, ext, Path.GetFileName(path));
                generated = SanitizeTitle(generated);
                if (generated.Length > 0)
                {
                    title = generated;
                    aiGenerated = true;
                    return true;
                }
            }

            title = SanitizeTitle(raw);
            if (title.Length == 0)
            {
                if (reason.Length == 0) reason = "未识别到文档标题";
                return false;
            }
            return true;
        }

        private static string GetFirstNonEmptyLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string[] lines = Regex.Split(text, @"\r\n|\n|\r");
            foreach (string line0 in lines)
            {
                string line = (line0 ?? "").Trim().Trim('\uFEFF').Trim();
                if (line.Length > 0) return line;
            }
            return "";
        }

        private static string ReadPlainTextTitleAndBody(string path, string ext, out bool explicitHeading, out string bodyText)
        {
            explicitHeading = false;
            bodyText = "";
            byte[] buf;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                int len = (int)Math.Min(fs.Length, 524288L);
                if (len <= 0) return "";
                buf = new byte[len];
                int read = 0;
                while (read < len)
                {
                    int n = fs.Read(buf, read, len - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read < len) len = read;
                string text = DecodeTextBytes(buf, len);
                string[] lines = Regex.Split(text, @"\r\n|\n|\r");
                string firstLine = "";
                List<string> bodyLines = new List<string>();
                bool markdown = (ext == ".md" || ext == ".markdown");
                foreach (string line0 in lines)
                {
                    string line = (line0 ?? "").Trim().Trim('\uFEFF').Trim();
                    if (line.Length == 0) continue;
                    if (markdown && Regex.IsMatch(line, @"^\s{0,3}(```|~~~)")) continue;
                    if (markdown && Regex.IsMatch(line, @"^\s{0,3}#{1,6}\s+\S"))
                    {
                        string h = Regex.Replace(line, @"^\s{0,3}#{1,6}\s*", "");
                        h = Regex.Replace(h, @"\s+#+\s*$", "");
                        h = Regex.Replace(h, @"[*_`]+", "").Trim();
                        if (firstLine.Length == 0)
                        {
                            firstLine = h;
                            explicitHeading = true;
                        }
                        if (h.Length > 0) bodyLines.Add(h);
                        continue;
                    }
                    string cleaned = markdown ? CleanMarkdownInline(line) : line;
                    if (cleaned.Length == 0) continue;
                    if (firstLine.Length == 0) firstLine = cleaned;
                    bodyLines.Add(cleaned);
                }
                bodyText = string.Join("\n", bodyLines.ToArray());
                return firstLine;
            }
        }

        private static string CleanMarkdownInline(string line)
        {
            if (string.IsNullOrEmpty(line)) return "";
            string s = line.Trim();
            s = Regex.Replace(s, @"^\s{0,3}>\s?", "");
            s = Regex.Replace(s, @"^\s{0,3}(?:[-*+•]|\d+[\.、)）])\s+", "");
            s = Regex.Replace(s, @"!\[([^\]]*)\]\([^)]*\)", "$1");
            s = Regex.Replace(s, @"\[([^\]]+)\]\([^)]*\)", "$1");
            s = Regex.Replace(s, @"[*_~`]+", "");
            s = Regex.Replace(s, @"\s+", " ").Trim();
            return s;
        }

        private static string GetDocxTitleAndBody(string zipPath, out bool explicitTitle, out string bodyText)
        {
            explicitTitle = false;
            bodyText = "";
            string metaTitle = GetOoxmlCoreTitle(zipPath);
            string docXml = ReadZipEntryText(zipPath, "word/document.xml");
            if (docXml.Length == 0)
            {
                if (!string.IsNullOrWhiteSpace(metaTitle)) explicitTitle = true;
                return metaTitle;
            }
            string heading = "";
            string firstPara = "";
            List<string> paras = new List<string>();
            try
            {
                XmlDocument doc = LoadXmlSafe(docXml);
                XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
                ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
                XmlNodeList pNodes = doc.SelectNodes("//w:p", ns);
                foreach (XmlNode p in pNodes)
                {
                    StringBuilder sb = new StringBuilder();
                    foreach (XmlNode t in p.SelectNodes(".//w:t", ns))
                    {
                        if (t.InnerText != null) sb.Append(t.InnerText);
                    }
                    string text = sb.ToString().Trim();
                    if (text.Length == 0) continue;
                    paras.Add(text);
                    if (firstPara.Length == 0) firstPara = text;
                    string style = "";
                    XmlNode styleNode = p.SelectSingleNode("./w:pPr/w:pStyle", ns);
                    if (styleNode != null)
                    {
                        XmlElement se = styleNode as XmlElement;
                        if (se != null) style = se.GetAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
                    }
                    if (heading.Length == 0 && style.Length > 0)
                    {
                        string sl = style.ToLowerInvariant();
                        if (sl.Contains("title") || sl.Contains("heading1") || sl == "1" || style.Contains("标题"))
                            heading = text;
                    }
                }
            }
            catch { }
            bodyText = string.Join("\n", paras.ToArray());
            if (heading.Length > 0)
            {
                explicitTitle = true;
                return heading;
            }
            if (!string.IsNullOrWhiteSpace(metaTitle))
            {
                explicitTitle = true;
                return metaTitle;
            }
            return firstPara;
        }

        private static string GetDocxTitle(string zipPath)
        {
            bool e;
            string b;
            return GetDocxTitleAndBody(zipPath, out e, out b);
        }

        private static string GetOdtTitleAndBody(string zipPath, out bool explicitTitle, out string bodyText)
        {
            explicitTitle = false;
            bodyText = "";
            string metaTitle = GetOdtMetaTitle(zipPath);
            string xml = ReadZipEntryText(zipPath, "content.xml");
            List<string> paras = new List<string>();
            if (xml.Length > 0)
            {
                try
                {
                    XmlDocument doc = LoadXmlSafe(xml);
                    foreach (XmlNode n in doc.GetElementsByTagName("*"))
                    {
                        if (!string.Equals(n.LocalName, "p", StringComparison.OrdinalIgnoreCase)) continue;
                        string t = Regex.Replace(n.InnerText ?? "", @"\s+", " ").Trim();
                        if (t.Length > 0) paras.Add(t);
                    }
                }
                catch { }
            }
            bodyText = string.Join("\n", paras.ToArray());
            if (!string.IsNullOrWhiteSpace(metaTitle))
            {
                explicitTitle = true;
                return metaTitle;
            }
            return paras.Count > 0 ? paras[0] : "";
        }

        /// <summary>判断首行/首段是否是“无标题正文段落”，而不是真正的文档标题。</summary>
        private static bool IsParagraphWithoutTitle(string firstLine, string bodyText)
        {
            string s = (firstLine ?? "").Trim();
            if (s.Length == 0) return true;
            string body = (bodyText ?? "").Trim();
            bool hasMoreText = body.Length > s.Length + 6;

            if (s.Length > 36) return true;
            if (Regex.IsMatch(s, @"^(?:本文|本报告|本方案|本通知|本次|本计划|本意见|本说明|文章|报告|方案|通知|随着|近年来|近期|近日|目前|当前|为了|现将|根据|按照|依据|我们|我司|本公司|各单位|各部门|各位|同志们|尊敬)"))
                return true;
            if (Regex.IsMatch(s, @"^\s*(?:[-*•·]|\d+[\.、)）]|[（(]\s*\d+\s*[）)]|[一二三四五六七八九十]+[、.])\s*\S"))
            {
                if (s.Length > 14) return true;
            }
            int sentenceMarks = Regex.Matches(s, @"[。！？!?；;]").Count;
            if (sentenceMarks >= 2) return true;
            if (sentenceMarks >= 1 && (s.Length > 16 || Regex.IsMatch(s, @"[。！？!?]$"))) return true;
            if (s.Length > 24 && Regex.IsMatch(s, @"[，,、]")) return true;
            if (hasMoreText && s.Length > 28) return true;
            if (s.Length > 30) return true;
            return false;
        }

        private static readonly string[] ChineseStopTerms = new string[]
        {
            "我们", "你们", "他们", "以及", "并且", "但是", "因为", "所以", "如果", "已经", "可以", "需要", "进行", "通过",
            "对于", "关于", "这个", "那个", "一个", "一种", "其中", "同时", "目前", "当前", "近日", "为了", "根据", "按照",
            "现将", "如下", "有关", "相关", "情况", "方面", "内容", "要求", "问题", "工作", "以及", "不断", "进一步", "切实"
        };

        private static readonly HashSet<string> EnglishStopWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "the", "and", "for", "with", "from", "this", "that", "these", "those", "into", "onto", "of", "to", "in", "on", "at",
            "by", "or", "an", "a", "is", "are", "was", "were", "be", "been", "being", "as", "it", "its", "we", "our", "us", "you",
            "your", "they", "their", "them", "he", "she", "his", "her", "have", "has", "had", "do", "does", "did", "will", "would",
            "can", "could", "should", "may", "might", "must", "not", "no", "but", "if", "then", "than", "so", "also", "very", "more",
            "most", "some", "any", "all", "each", "every", "about", "after", "before", "during", "over", "under", "between", "through",
            "there", "here", "when", "where", "which", "who", "whom", "what", "how", "why", "while", "such", "other", "another",
            "recently", "currently", "now", "today", "new", "one", "two", "three", "first", "second", "third"
        };

        private static string NormalizeDocumentText(string text, string ext)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string s = text.Replace("\r\n", "\n").Replace('\r', '\n');
            s = s.Replace('\uFEFF', ' ').Replace('\u200B', ' ').Replace('\u3000', ' ');
            if (ext == ".md" || ext == ".markdown")
            {
                s = Regex.Replace(s, @"!\[([^\]]*)\]\([^)]*\)", "$1");
                s = Regex.Replace(s, @"\[([^\]]+)\]\([^)]*\)", "$1");
                s = Regex.Replace(s, @"(?m)^\s{0,3}(?:#{1,6}|>|[-*+•])\s*", "");
                s = Regex.Replace(s, @"[*_~`]+", "");
            }
            s = Regex.Replace(s, @"(?m)^\s*\d+[\.、)）]\s*", "");
            s = Regex.Replace(s, @"[ \t]+", " ");
            s = Regex.Replace(s, @"\n{2,}", "\n");
            s = s.Trim();
            if (s.Length > 16000) s = s.Substring(0, 16000);
            return s;
        }

        private static int CountCjk(string s)
        {
            if (string.IsNullOrEmpty(s)) return 0;
            int n = 0;
            foreach (char ch in s)
            {
                if (ch >= '\u4e00' && ch <= '\u9fff') n++;
            }
            return n;
        }

        private static string GenerateAiTitle(string bodyText, string ext, string fileName)
        {
            string text = NormalizeDocumentText(bodyText, ext);
            if (text.Length < 8) return "";
            int cjk = CountCjk(text);
            int latin = 0;
            foreach (char ch in text)
            {
                if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z')) latin++;
            }
            string title = "";
            if (cjk >= 6 || (cjk > 0 && cjk * 2 >= Math.Max(1, latin / 2)))
                title = GenerateChineseAiTitle(text);
            else
                title = GenerateEnglishAiTitle(text);

            title = Regex.Replace((title ?? "").Trim(), @"\s+", " ");
            title = title.Trim(' ', '.', '。', '，', ',', '、', '；', ';', '：', ':', '!', '！', '?', '？', '"', '“', '”', '\'', '‘', '’');
            title = Regex.Replace(title, @"[\\/:*?""<>|\r\n\t]+", " ").Trim();
            if (title.Length > 60)
            {
                string cut = title.Substring(0, 60);
                int sp = cut.LastIndexOf(' ');
                if (sp >= 20) cut = cut.Substring(0, sp);
                title = cut.Trim();
            }
            return title;
        }

        private static string GenerateChineseAiTitle(string text)
        {
            // 提取正文中的高频中文词组，用于给包含核心主题的句子加权
            Dictionary<string, int> termFreq = new Dictionary<string, int>(StringComparer.Ordinal);
            MatchCollection runs = Regex.Matches(text, @"[\u4e00-\u9fff]{2,}");
            foreach (Match run in runs)
            {
                string seg = run.Value;
                for (int n = 2; n <= 4; n++)
                {
                    for (int i = 0; i + n <= seg.Length; i++)
                    {
                        string term = seg.Substring(i, n);
                        bool stop = false;
                        foreach (string st in ChineseStopTerms)
                        {
                            if (term == st) { stop = true; break; }
                        }
                        if (stop) continue;
                        int c;
                        termFreq.TryGetValue(term, out c);
                        termFreq[term] = c + 1;
                    }
                }
            }

            string[] rawParts = Regex.Split(text, @"(?<=[。！？!?；;])|\n+");
            List<string> sentences = new List<string>();
            foreach (string part0 in rawParts)
            {
                string part = (part0 ?? "").Trim();
                part = Regex.Replace(part, @"^(?:[-*•·]|\d+[\.、)）]|[一二三四五六七八九十]+[、.])\s*", "");
                part = part.Trim('"', '“', '”', '「', '」', ' ');
                if (part.Length < 4) continue;
                sentences.Add(part);
            }
            if (sentences.Count == 0) sentences.Add(text);

            string best = "";
            double bestScore = double.MinValue;
            for (int idx = 0; idx < sentences.Count && idx < 40; idx++)
            {
                string s = sentences[idx];
                string core = Regex.Replace(s, @"[。！？!?；;，,、：:\s]+$", "").Trim();
                if (core.Length < 4) continue;
                double score = 0;
                if (idx == 0) score += 4.5;
                else if (idx == 1) score += 1.6;
                else score += Math.Max(0, 1.0 - idx * 0.08);
                int len = core.Length;
                if (len >= 8 && len <= 26) score += 3.0;
                else if (len <= 34) score += 1.5;
                else if (len > 46) score -= 3.0;
                else score += 0.3;
                if (Regex.IsMatch(core, @"^(?:本文|本报告|本方案|本通知|本次|文章|报告|方案|随着|近年来|近期|近日|目前|当前|为了|现将|根据|按照|依据|我们|我司|本公司|各单位|各部门|各位|同志们)"))
                    score -= 1.7;
                if (Regex.IsMatch(core, @"(?:总结|报告|方案|计划|通知|申请|合同|协议|纪要|分析|调研|说明|制度|办法|意见|建议|批复|公函|公告|通报|研究|规划|措施|安排|汇报|述职|心得|体会)"))
                    score += 0.8;
                HashSet<string> seenInSent = new HashSet<string>();
                int topicHits = 0;
                for (int n = 2; n <= 4; n++)
                {
                    string cjkOnly = core;
                    foreach (Match run in Regex.Matches(cjkOnly, @"[\u4e00-\u9fff]{2,}"))
                    {
                        string seg = run.Value;
                        for (int i = 0; i + n <= seg.Length; i++)
                        {
                            string term = seg.Substring(i, n);
                            int f;
                            if (!termFreq.TryGetValue(term, out f) || f < 2) continue;
                            if (!seenInSent.Add(term)) continue;
                            topicHits += Math.Min(f, 5);
                        }
                    }
                }
                score += Math.Min(topicHits, 30) * 0.08;
                if (score > bestScore)
                {
                    bestScore = score;
                    best = core;
                }
            }

            if (best.Length == 0) best = sentences[0];
            string title = CompressChineseTitle(best);
            if (title.Length < 2)
            {
                title = Regex.Replace(text, @"\s+", " ");
                title = TrimChineseTitle(title, 20);
            }
            return title;
        }

        private static string CompressChineseTitle(string sentence)
        {
            string t = Regex.Replace((sentence ?? "").Trim(), @"[。！？!?；;，,、：:\s]+$", "");
            t = Regex.Replace(t, @"^(?:本文|本报告|本方案|本通知|本次|文章|报告|方案)(?:主要)?(?:介绍|阐述|说明|分析|讨论|论述|总结|提出|研究|汇报)?(?:了|的是|是)?\s*", "");
            Match sub = Regex.Match(t, @"^(?:随着|为了|根据|按照|依据|在[^，,。]{1,24}(?:背景|形势|情况|条件)?下|近年来|近期|近日)[^，,。；;]{0,36}[，,]\s*(.+)$");
            if (sub.Success) t = sub.Groups[1].Value;
            t = Regex.Replace(t, @"^(?:公司|单位|我司|本公司|集团|企业|学校|工厂|团队|各部门|部门|我们|党委|政府|委员会|办公室)(?:于[^，,。；;]{0,14})?(?:召开|举办|组织|开展|举行|启动|实施|推进|完成)了?", "");
            t = Regex.Replace(t, @"\s+", " ").Trim();
            if (t.Length > 28)
            {
                string[] clauses = Regex.Split(t, @"[，,；;：:]");
                string chosen = "";
                foreach (string c0 in clauses)
                {
                    string c = c0.Trim();
                    if (c.Length < 6) continue;
                    if (c.Length <= 26) { chosen = c; break; }
                    if (chosen.Length == 0) chosen = c;
                }
                if (chosen.Length == 0) chosen = t;
                t = chosen;
            }
            t = TrimChineseTitle(t, 28);
            t = t.TrimEnd('，', ',', '、', '：', ':', '的');
            return t.Trim();
        }

        private static string TrimChineseTitle(string s, int maxLen)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Trim();
            if (s.Length <= maxLen) return s;
            string sub = s.Substring(0, maxLen);
            int cut = -1;
            for (int i = sub.Length - 1; i >= Math.Min(8, sub.Length - 1); i--)
            {
                char c = sub[i];
                if (c == '，' || c == ',' || c == '、' || c == '；' || c == ';' || c == '：' || c == ' ' || c == '的')
                {
                    cut = i;
                    break;
                }
            }
            if (cut >= 8) sub = sub.Substring(0, cut);
            return sub.Trim();
        }

        private static string GenerateEnglishAiTitle(string text)
        {
            Dictionary<string, int> freq = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (Match m in Regex.Matches(text, @"[A-Za-z][A-Za-z'-]{1,}"))
            {
                string w = m.Value.ToLowerInvariant().Trim('\'', '-');
                if (w.Length < 3 || EnglishStopWords.Contains(w)) continue;
                int c;
                freq.TryGetValue(w, out c);
                freq[w] = c + 1;
            }

            string[] rawParts = Regex.Split(text, @"(?<=[.!?])\s+|\n+");
            List<string> sentences = new List<string>();
            foreach (string part0 in rawParts)
            {
                string part = (part0 ?? "").Trim();
                part = Regex.Replace(part, @"^(?:[-*•·]|\d+[\.、)）])\s*", "");
                if (part.Length < 4) continue;
                sentences.Add(part);
            }
            if (sentences.Count == 0) sentences.Add(text);

            string best = "";
            double bestScore = double.MinValue;
            for (int idx = 0; idx < sentences.Count && idx < 40; idx++)
            {
                string s = sentences[idx];
                string core = s.Trim().TrimEnd('.', '!', '?', ';', ',');
                MatchCollection words = Regex.Matches(core, @"[A-Za-z][A-Za-z'-]{1,}");
                if (words.Count == 0) continue;
                double score = idx == 0 ? 4.0 : (idx == 1 ? 1.5 : Math.Max(0, 1.0 - idx * 0.08));
                int wc = words.Count;
                if (wc >= 4 && wc <= 16) score += 3.0;
                else if (wc <= 22) score += 1.2;
                else score -= 2.5;
                int contentHits = 0;
                HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (Match wm in words)
                {
                    string w = wm.Value.ToLowerInvariant().Trim('\'', '-');
                    if (w.Length < 3 || EnglishStopWords.Contains(w)) continue;
                    int f;
                    if (freq.TryGetValue(w, out f) && seen.Add(w)) contentHits += Math.Min(f, 5);
                }
                score += Math.Min(contentHits, 24) * 0.12;
                if (Regex.IsMatch(core, @"^(?:we|our|this|these|in|with|as|recently|currently|to)\b", RegexOptions.IgnoreCase)) score -= 1.3;
                if (Regex.IsMatch(core, @"\b(?:summary|report|proposal|plan|notice|agreement|analysis|research|guide|manual|policy|review|memo|request|application|meeting|minutes)\b", RegexOptions.IgnoreCase))
                    score += 0.8;
                if (score > bestScore)
                {
                    bestScore = score;
                    best = core;
                }
            }

            if (best.Length == 0)
            {
                var top = freq.OrderByDescending(delegate(KeyValuePair<string, int> kv) { return kv.Value; })
                              .ThenByDescending(delegate(KeyValuePair<string, int> kv) { return kv.Key.Length; })
                              .Take(3).Select(delegate(KeyValuePair<string, int> kv) { return kv.Key; }).ToList();
                best = string.Join(" ", top.ToArray());
            }
            else
            {
                Match sub = Regex.Match(best, @"^(?:As|With|In order to|Recently|Currently|To)\b[^,]{1,80},\s*(.+)$", RegexOptions.IgnoreCase);
                if (sub.Success) best = sub.Groups[1].Value;
            }

            List<string> kept = new List<string>();
            foreach (Match wm in Regex.Matches(best, @"[A-Za-z][A-Za-z'-]{1,}"))
            {
                string w = wm.Value;
                string wl = w.ToLowerInvariant();
                if (kept.Count == 0)
                {
                    if (EnglishStopWords.Contains(wl) || wl == "recently" || wl == "currently" || wl == "today") continue;
                }
                if (kept.Count >= 6) break;
                kept.Add(w);
            }
            while (kept.Count > 2)
            {
                string last = kept[kept.Count - 1].ToLowerInvariant();
                if (EnglishStopWords.Contains(last)) kept.RemoveAt(kept.Count - 1);
                else break;
            }
            if (kept.Count == 0) return "";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < kept.Count; i++)
            {
                if (i > 0) sb.Append(' ');
                string w = kept[i];
                if (w.Length == 0) continue;
                sb.Append(char.ToUpperInvariant(w[0]));
                if (w.Length > 1) sb.Append(w.Substring(1).ToLowerInvariant());
            }
            return sb.ToString().Trim();
        }

        private static XmlDocument LoadXmlSafe(string xml)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            using (StringReader sr = new StringReader(xml))
            using (XmlReader xr = XmlReader.Create(sr, settings))
            {
                doc.Load(xr);
            }
            return doc;
        }

        private static string ReadZipEntryText(string zipPath, string entryName)
        {
            try
            {
                using (FileStream fs = new FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
                {
                    ZipArchiveEntry entry = null;
                    try { entry = zip.GetEntry(entryName); } catch { }
                    if (entry == null)
                    {
                        foreach (ZipArchiveEntry e in zip.Entries)
                        {
                            if (string.Equals(e.FullName, entryName, StringComparison.OrdinalIgnoreCase)) { entry = e; break; }
                        }
                    }
                    if (entry == null) return "";
                    using (Stream s = entry.Open())
                    using (StreamReader sr = new StreamReader(s, Encoding.UTF8, true))
                    {
                        return sr.ReadToEnd();
                    }
                }
            }
            catch { return ""; }
        }

        private static string GetXmlElementByLocalName(string xml, string localName)
        {
            if (string.IsNullOrEmpty(xml)) return "";
            try
            {
                XmlDocument doc = LoadXmlSafe(xml);
                foreach (XmlNode n in doc.GetElementsByTagName("*"))
                {
                    if (string.Equals(n.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                    {
                        string t = (n.InnerText ?? "").Trim();
                        if (t.Length > 0) return t;
                    }
                }
            }
            catch { }
            return "";
        }

        private static string GetFirstXmlTextFromZip(string zipPath, string entryName, string localName)
        {
            string xml = ReadZipEntryText(zipPath, entryName);
            if (xml.Length == 0) return "";
            try
            {
                XmlDocument doc = LoadXmlSafe(xml);
                foreach (XmlNode n in doc.GetElementsByTagName("*"))
                {
                    if (string.Equals(n.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                    {
                        string t = (n.InnerText ?? "").Trim();
                        if (t.Length > 0) return t;
                    }
                }
            }
            catch { }
            return "";
        }

        private static string GetOoxmlCoreTitle(string zipPath)
        {
            string xml = ReadZipEntryText(zipPath, "docProps/core.xml");
            return GetXmlElementByLocalName(xml, "title");
        }

        private static string GetOdtMetaTitle(string zipPath)
        {
            string xml = ReadZipEntryText(zipPath, "meta.xml");
            return GetXmlElementByLocalName(xml, "title");
        }

        private static string DecodeTextBytes(byte[] buf, int len)
        {
            if (len >= 3 && buf[0] == 0xEF && buf[1] == 0xBB && buf[2] == 0xBF)
                return Encoding.UTF8.GetString(buf, 3, len - 3);
            if (len >= 2 && buf[0] == 0xFF && buf[1] == 0xFE)
                return Encoding.Unicode.GetString(buf, 2, len - 2);
            if (len >= 2 && buf[0] == 0xFE && buf[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(buf, 2, len - 2);
            UTF8Encoding strict = new UTF8Encoding(false, true);
            for (int drop = 0; drop <= 3; drop++)
            {
                if (len - drop <= 0) break;
                try { return strict.GetString(buf, 0, len - drop); }
                catch { }
            }
            try { return Encoding.GetEncoding(936).GetString(buf, 0, len); }
            catch { return Encoding.Default.GetString(buf, 0, len); }
        }

        private static string ReadFirstTextLine(string path, string ext)
        {
            byte[] buf;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                int len = (int)Math.Min(fs.Length, 262144L);
                if (len <= 0) return "";
                buf = new byte[len];
                int read = 0;
                while (read < len)
                {
                    int n = fs.Read(buf, read, len - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read < len) len = read;
                string text = DecodeTextBytes(buf, len);
                string[] lines = Regex.Split(text, @"\r\n|\n|\r");
                foreach (string line0 in lines)
                {
                    string line = (line0 ?? "").Trim().Trim('\uFEFF').Trim();
                    if (line.Length == 0) continue;
                    if (ext == ".md" || ext == ".markdown")
                    {
                        line = Regex.Replace(line, @"^\s{0,3}#{1,6}\s*", "");
                        line = line.Trim('*', '_', '`').Trim();
                        if (line.Length == 0) continue;
                    }
                    return line;
                }
            }
            return "";
        }

        private static string ExtractRtfBodyText(string path)
        {
            byte[] buf;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                int len = (int)Math.Min(fs.Length, 524288L);
                if (len <= 0) return "";
                buf = new byte[len];
                int read = 0;
                while (read < len)
                {
                    int n = fs.Read(buf, read, len - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read < len) len = read;
                if (len < buf.Length) Array.Resize(ref buf, len);
            }
            string rtf = Encoding.GetEncoding(28591).GetString(buf);
            rtf = Regex.Replace(rtf, @"\\par[d]?\b", "\n");
            rtf = Regex.Replace(rtf, @"\\u(-?\d+)\??", delegate(Match m)
            {
                int v;
                int.TryParse(m.Groups[1].Value, out v);
                return ((char)(v & 0xFFFF)).ToString();
            });
            rtf = Regex.Replace(rtf, @"\\'([0-9a-fA-F]{2})", " ");
            rtf = Regex.Replace(rtf, @"\\[a-zA-Z]+-?\d* ?", " ");
            rtf = rtf.Replace("{", "").Replace("}", "");
            string[] lines = Regex.Split(rtf, @"\r\n|\n|\r");
            List<string> kept = new List<string>();
            foreach (string line0 in lines)
            {
                string line = Regex.Replace(line0 ?? "", @"\s+", " ").Trim();
                if (line.Length > 0) kept.Add(line);
            }
            return string.Join("\n", kept.ToArray());
        }

        private static string ExtractRtfTitle(string path)
        {
            return GetFirstNonEmptyLine(ExtractRtfBodyText(path));
        }

        private static string ExtractPdfTitle(string path)
        {
            byte[] buf;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                int cap = 16 * 1024 * 1024;
                int len = (int)Math.Min(fs.Length, (long)cap);
                if (len <= 0) return "";
                buf = new byte[len];
                int read = 0;
                while (read < len)
                {
                    int n = fs.Read(buf, read, len - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read < len) len = read;
                if (len < buf.Length) Array.Resize(ref buf, len);
            }
            Encoding latin1 = Encoding.GetEncoding(28591);
            string text = latin1.GetString(buf);

            // 1) XMP 元数据中的 dc:title
            Match mx = Regex.Match(text, @"<dc:title\b[^>]*>.*?<rdf:li\b[^>]*>(.*?)</rdf:li>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            if (mx.Success)
            {
                string rawBytes = mx.Groups[1].Value;
                string decodedX = SafeUtf8FromLatin1(rawBytes, latin1).Trim();
                if (decodedX.StartsWith("<![CDATA[", StringComparison.Ordinal))
                {
                    decodedX = decodedX.Substring(9);
                    int endIdx = decodedX.LastIndexOf("]]>", StringComparison.Ordinal);
                    if (endIdx >= 0) decodedX = decodedX.Substring(0, endIdx);
                }
                decodedX = System.Net.WebUtility.HtmlDecode(decodedX).Trim();
                if (decodedX.Length > 0) return decodedX;
            }

            // 2) PDF Info 字典中的 /Title
            Match m = Regex.Match(text, @"/Title\s*(\((?:\\.|[^\\()])*\)|<[0-9A-Fa-f\s]+>)", RegexOptions.Singleline);
            if (m.Success)
            {
                string tok = m.Groups[1].Value;
                try
                {
                    if (tok.StartsWith("("))
                    {
                        string literal = tok.Substring(1, tok.Length - 2);
                        List<byte> bytes = new List<byte>();
                        for (int i = 0; i < literal.Length; i++)
                        {
                            char c = literal[i];
                            if (c == '\\' && i + 1 < literal.Length)
                            {
                                i++;
                                char e = literal[i];
                                if (e == 'n') bytes.Add(10);
                                else if (e == 'r') bytes.Add(13);
                                else if (e == 't') bytes.Add(9);
                                else if (e == 'b') bytes.Add(8);
                                else if (e == 'f') bytes.Add(12);
                                else if (e == '(') bytes.Add(40);
                                else if (e == ')') bytes.Add(41);
                                else if (e == '\\') bytes.Add(92);
                                else if (e >= '0' && e <= '7')
                                {
                                    int val = e - '0';
                                    for (int k = 0; k < 2 && i + 1 < literal.Length; k++)
                                    {
                                        char d = literal[i + 1];
                                        if (d < '0' || d > '7') break;
                                        i++;
                                        val = val * 8 + (d - '0');
                                    }
                                    bytes.Add((byte)(val & 255));
                                }
                                else if (e == '\r' || e == '\n')
                                {
                                    if (e == '\r' && i + 1 < literal.Length && literal[i + 1] == '\n') i++;
                                }
                                else
                                {
                                    bytes.Add((byte)(e & 255));
                                }
                            }
                            else
                            {
                                bytes.Add((byte)(c & 255));
                            }
                        }
                        string dt = DecodePdfBytes(bytes);
                        if (dt.Trim().Length > 0) return dt.Trim();
                    }
                    else
                    {
                        string hex = Regex.Replace(tok.Trim('<', '>'), @"\s+", "");
                        if (hex.Length % 2 == 1) hex += "0";
                        List<byte> bytes = new List<byte>();
                        for (int i = 0; i + 1 < hex.Length; i += 2)
                        {
                            int hv;
                            if (!int.TryParse(hex.Substring(i, 2), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out hv)) break;
                            bytes.Add((byte)hv);
                        }
                        string dt = DecodePdfBytes(bytes);
                        if (dt.Trim().Length > 0) return dt.Trim();
                    }
                }
                catch { }
            }
            return "";
        }

        private static string SafeUtf8FromLatin1(string latin1Text, Encoding latin1)
        {
            try { return Encoding.UTF8.GetString(latin1.GetBytes(latin1Text)); }
            catch { return latin1Text; }
        }

        private static string DecodePdfBytes(List<byte> data)
        {
            if (data == null || data.Count == 0) return "";
            if (data.Count >= 2 && data[0] == 0xFE && data[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(data.ToArray(), 2, data.Count - 2);
            if (data.Count >= 2 && data[0] == 0xFF && data[1] == 0xFE)
                return Encoding.Unicode.GetString(data.ToArray(), 2, data.Count - 2);
            byte[] arr = data.ToArray();
            try { return new UTF8Encoding(false, true).GetString(arr); }
            catch { }
            try { return Encoding.GetEncoding(936).GetString(arr); }
            catch { return Encoding.Default.GetString(arr); }
        }

        /// <summary>通过 Windows 外壳读取文件“标题”属性（适用于旧版 .doc/.xls/.ppt 等）。</summary>
        private static string GetShellDocumentTitle(string path)
        {
            string result = "";
            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null) return "";
                Thread t = new Thread(delegate()
                {
                    object shell = null;
                    object ns = null;
                    object item = null;
                    try
                    {
                        shell = Activator.CreateInstance(shellType);
                        ns = shellType.InvokeMember("NameSpace", BindingFlags.InvokeMethod, null, shell, new object[] { Path.GetDirectoryName(path) });
                        if (ns == null) return;
                        item = ns.GetType().InvokeMember("ParseName", BindingFlags.InvokeMethod, null, ns, new object[] { Path.GetFileName(path) });
                        if (item == null) return;
                        object val = item.GetType().InvokeMember("ExtendedProperty", BindingFlags.InvokeMethod, null, item, new object[] { "System.Title" });
                        if (val != null) result = Convert.ToString(val);
                    }
                    catch { }
                    finally
                    {
                        try { if (item != null && Marshal.IsComObject(item)) Marshal.ReleaseComObject(item); } catch { }
                        try { if (ns != null && Marshal.IsComObject(ns)) Marshal.ReleaseComObject(ns); } catch { }
                        try { if (shell != null && Marshal.IsComObject(shell)) Marshal.ReleaseComObject(shell); } catch { }
                    }
                });
                t.IsBackground = true;
                t.SetApartmentState(ApartmentState.STA);
                t.Start();
                if (!t.Join(4000)) return "";
                return (result ?? "").Trim();
            }
            catch { return ""; }
        }
    }

    /// <summary>批量修改文档时，单个文档的匹配与修改预览信息。</summary>
    public class DocModifyItem
    {
        public string Folder = "";
        public string FullPath = "";
        public string FileName = "";
        public bool Supported = false;
        public string Preview = "";
        public string Note = "";
        public string DetectedEncoding = "";
        public string ConversionNote = "";
        public bool NeedsEncodingConversion = false;
        public bool NeedsSimplifiedConversion = false;
        public bool NeedsAiCleanup = false;

        public bool NeedsNormalization
        {
            get { return NeedsEncodingConversion || NeedsSimplifiedConversion || NeedsAiCleanup; }
        }

        public bool CanModify
        {
            get { return Supported && NeedsNormalization; }
        }
    }

    /// <summary>批量处理文档前的扫描方案。</summary>
    public class DocModifyPlan
    {
        public string RootFolder = "";
        public List<DocModifyItem> Items = new List<DocModifyItem>();

        public int ModifiableCount
        {
            get
            {
                int n = 0;
                foreach (DocModifyItem item in Items) if (item.CanModify) n++;
                return n;
            }
        }
    }

    /// <summary>批量处理文档执行结果。</summary>
    public class DocModifyResult
    {
        public bool Success = true;
        public bool Cancelled = false;
        public int NormalizedDocuments = 0;
        public List<string> Modified = new List<string>();
        public List<string> Failed = new List<string>();
        public List<string> Errors = new List<string>();
    }

    /// <summary>豆包 AI 文档清理统计信息。</summary>
    public class DocumentAiCleanStats
    {
        public int Urls = 0;
        public int Gibberish = 0;
        public int Spaces = 0;
        public int Punctuation = 0;

        public bool HasChanges
        {
            get { return Urls > 0 || Gibberish > 0 || Spaces > 0 || Punctuation > 0; }
        }

        public int Total
        {
            get { return Urls + Gibberish + Spaces + Punctuation; }
        }

        public void Add(DocumentAiCleanStats other)
        {
            if (other == null) return;
            Urls += other.Urls;
            Gibberish += other.Gibberish;
            Spaces += other.Spaces;
            Punctuation += other.Punctuation;
        }

        public string BuildSummary()
        {
            List<string> parts = new List<string>();
            if (Urls > 0) parts.Add("高频网址 " + Urls.ToString() + " 处");
            if (Gibberish > 0) parts.Add("英文乱码/异常字符 " + Gibberish.ToString() + " 处");
            if (Spaces > 0) parts.Add("高频空格 " + Spaces.ToString() + " 处");
            if (Punctuation > 0) parts.Add("中文半角符号 " + Punctuation.ToString() + " 处");
            return string.Join("、", parts.ToArray());
        }
    }

    /// <summary>豆包 AI 文档清理上下文：跨文本统计高频网址。</summary>
    public class DocumentAiCleanContext
    {
        public bool RemoveAllUrls = false;
        public HashSet<string> RepeatedUrls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>豆包 AI 文档内容清理：屏蔽高频网址、英文乱码、高频空格，并规范中文半角符号。</summary>
    public static class DoubaoDocumentAiCleaner
    {
        private static readonly Regex UrlRegex = new Regex(@"(?i)\b(?:https?://|ftp://|www\.)[^\s<>""'\u3000，。；！？）】》」』]+", RegexOptions.Compiled);
        private static readonly Regex MojibakeRunRegex = new Regex(@"(?=[^\x00-\x7F\u4E00-\u9FFF\u3000-\u303F\uFF00-\uFFEF]*[\u00C0-\u00FF])[^\x00-\x7F\u4E00-\u9FFF\u3000-\u303F\uFF00-\uFFEF]{2,}", RegexOptions.Compiled);
        private static readonly Regex LineSplitRegex = new Regex(@"\r\n|\n|\r", RegexOptions.Compiled);
        private static readonly Regex UrlBulletRegex = new Regex(@"^(?:[-*•·]+|\d+[\.、)])\s*", RegexOptions.Compiled);
        private static readonly Regex EmptyBracketRegex = new Regex(@"[（(]\s*[)）]|\[\s*\]", RegexOptions.Compiled);
        private static readonly Regex KnownMojibakeRegex = new Regex(@"(?:锟斤拷|烫烫烫|屯屯屯)+", RegexOptions.Compiled);
        private static readonly Regex ControlCharsRegex = new Regex(@"[\uFFFD\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F\uFEFF\u200B-\u200D\u2060\u00AD]+", RegexOptions.Compiled);
        private static readonly Regex AsciiWordRegex = new Regex(@"\b[A-Za-z]{4,}\b", RegexOptions.Compiled);
        private static readonly Regex LongAlnumRegex = new Regex(@"\b[A-Za-z0-9]{16,}\b", RegexOptions.Compiled);
        private static readonly Regex SpaceRunRegex = new Regex(@"[\t\u00A0\u3000\u2000-\u200A]+", RegexOptions.Compiled);
        private static readonly Regex MultiSpaceRegex = new Regex(@"[ ]{2,}", RegexOptions.Compiled);
        private static readonly Regex CjkInnerSpaceRegex = new Regex(@"(?<=[\u4E00-\u9FFF])[ ]+(?=[\u4E00-\u9FFF])", RegexOptions.Compiled);
        private static readonly Regex CjkRegex = new Regex(@"[\u4E00-\u9FFF]", RegexOptions.Compiled);
        private static readonly Regex CjkBeforeHalfPunctSpaceRegex = new Regex(@"(?<=[\u4E00-\u9FFF])[ ]+(?=[,\.!\?:;])", RegexOptions.Compiled);
        private static readonly Regex CjkAfterHalfPunctSpaceRegex = new Regex(@"(?<=[,\.!\?:;])[ ]+(?=[\u4E00-\u9FFF])", RegexOptions.Compiled);
        private static readonly Regex EllipsisRegex = new Regex(@"\.{3,}", RegexOptions.Compiled);
        private static readonly Regex CjkDoubleQuoteRegex = new Regex(@"""([^""\r\n]*[\u4E00-\u9FFF][^""\r\n]*)""", RegexOptions.Compiled);
        private static readonly Regex FullPunctBeforeSpaceRegex = new Regex(@"[ ]+(?=[，。！？；：、）】》」』])", RegexOptions.Compiled);
        private static readonly Regex FullPunctAfterSpaceRegex = new Regex(@"(?<=[，。！？；：、（【《「『])[ ]+", RegexOptions.Compiled);
        private const string UrlTrailingChars = ".,;:!?)]}>'\"，。；：！？）】》」』、";

        public static DocumentAiCleanContext BuildContext(IEnumerable<string> texts)
        {
            DocumentAiCleanContext ctx = new DocumentAiCleanContext();
            Dictionary<string, int> counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            int totalUrls = 0;
            if (texts != null)
            {
                foreach (string text in texts)
                {
                    if (string.IsNullOrEmpty(text)) continue;
                    foreach (Match m in UrlRegex.Matches(text))
                    {
                        string url = TrimUrlEnds(m.Value);
                        if (url.Length == 0) continue;
                        totalUrls++;
                        if (counts.ContainsKey(url)) counts[url]++;
                        else counts[url] = 1;
                    }
                }
            }
            if (totalUrls >= 4) ctx.RemoveAllUrls = true;
            foreach (KeyValuePair<string, int> kv in counts)
            {
                if (kv.Value >= 2) ctx.RepeatedUrls.Add(kv.Key);
            }
            return ctx;
        }

        public static string Clean(string text, DocumentAiCleanContext context, bool trimOuter, out DocumentAiCleanStats stats)
        {
            stats = new DocumentAiCleanStats();
            if (string.IsNullOrEmpty(text)) return text ?? "";
            DocumentAiCleanStats st = stats;
            if (context == null) context = new DocumentAiCleanContext();

            string newline = "\r\n";
            if (text.IndexOf('\n') >= 0 && text.IndexOf("\r\n", StringComparison.Ordinal) < 0) newline = "\n";
            else if (text.IndexOf('\n') < 0 && text.IndexOf('\r') >= 0) newline = "\r";

            // 1. 屏蔽网址：整行网址、重复出现的网址；文档中网址达到 4 处及以上时视为高频，全部屏蔽
            string[] lines = LineSplitRegex.Split(text);
            List<string> keptLines = new List<string>();
            for (int li = 0; li < lines.Length; li++)
            {
                string line = lines[li];
                string trimmed = line.Trim();
                if (trimmed.Length > 0)
                {
                    string core = UrlBulletRegex.Replace(trimmed, "");
                    core = TrimUrlEnds(core.Trim());
                    Match whole = UrlRegex.Match(core);
                    if (whole.Success && whole.Index == 0 && whole.Length == core.Length)
                    {
                        st.Urls++;
                        continue;
                    }
                }
                bool removedUrlOnLine = false;
                string replaced = UrlRegex.Replace(line, delegate(Match m)
                {
                    string url = TrimUrlEnds(m.Value);
                    if (context.RemoveAllUrls || context.RepeatedUrls.Contains(url))
                    {
                        st.Urls++;
                        removedUrlOnLine = true;
                        return m.Value.Substring(Math.Min(url.Length, m.Value.Length));
                    }
                    return m.Value;
                });
                if (removedUrlOnLine) replaced = EmptyBracketRegex.Replace(replaced, "");
                keptLines.Add(replaced);
            }
            string s = string.Join(newline, keptLines.ToArray());

            // 2. 清理乱码：替换字符、控制字符、常见 mojibake 片段和随机英文乱码
            s = KnownMojibakeRegex.Replace(s, delegate(Match m)
            {
                st.Gibberish++;
                return "";
            });
            s = ControlCharsRegex.Replace(s, delegate(Match m)
            {
                st.Gibberish++;
                return "";
            });
            s = MojibakeRunRegex.Replace(s, delegate(Match m)
            {
                st.Gibberish++;
                return "";
            });
            s = AsciiWordRegex.Replace(s, delegate(Match m)
            {
                if (IsEnglishGibberish(m.Value))
                {
                    st.Gibberish++;
                    return "";
                }
                return m.Value;
            });
            s = LongAlnumRegex.Replace(s, delegate(Match m)
            {
                string token = m.Value;
                bool hasLetter = false;
                bool hasDigit = false;
                int vowels = 0;
                for (int i = 0; i < token.Length; i++)
                {
                    char c = token[i];
                    if (char.IsLetter(c)) hasLetter = true;
                    if (char.IsDigit(c)) hasDigit = true;
                    if ("aeiouAEIOU".IndexOf(c) >= 0) vowels++;
                }
                if (hasLetter && hasDigit && vowels * 100 < token.Length * 18)
                {
                    st.Gibberish++;
                    return "";
                }
                return token;
            });

            // 3. 清理高频空格：制表符/全角空格归一化、连续空格压缩、中文间空格去除、空行压缩
            s = SpaceRunRegex.Replace(s, delegate(Match m)
            {
                st.Spaces++;
                return " ";
            });
            s = MultiSpaceRegex.Replace(s, delegate(Match m)
            {
                st.Spaces++;
                return " ";
            });
            s = CjkInnerSpaceRegex.Replace(s, delegate(Match m)
            {
                st.Spaces++;
                return "";
            });
            if (trimOuter)
            {
                string[] arr = LineSplitRegex.Split(s);
                List<string> outs = new List<string>();
                bool lastBlank = false;
                for (int i = 0; i < arr.Length; i++)
                {
                    string rawLine = arr[i];
                    string line = rawLine.Trim(' ', '\t');
                    if (line.Length != rawLine.Length) st.Spaces++;
                    if (line.Length == 0)
                    {
                        if (outs.Count == 0 || lastBlank)
                        {
                            if (outs.Count > 0) st.Spaces++;
                            continue;
                        }
                        outs.Add("");
                        lastBlank = true;
                        continue;
                    }
                    outs.Add(line);
                    lastBlank = false;
                }
                while (outs.Count > 0 && outs[outs.Count - 1].Length == 0) outs.RemoveAt(outs.Count - 1);
                s = string.Join(newline, outs.ToArray());
            }

            // 4. 中文文档半角符号规范化
            if (CjkRegex.IsMatch(s))
            {
                s = CjkBeforeHalfPunctSpaceRegex.Replace(s, delegate(Match m)
                {
                    st.Spaces++;
                    return "";
                });
                s = CjkAfterHalfPunctSpaceRegex.Replace(s, delegate(Match m)
                {
                    st.Spaces++;
                    return "";
                });
                s = EllipsisRegex.Replace(s, delegate(Match m)
                {
                    st.Punctuation++;
                    return "……";
                });
                s = CjkDoubleQuoteRegex.Replace(s, delegate(Match m)
                {
                    st.Punctuation += 2;
                    return "“" + m.Groups[1].Value + "”";
                });
                StringBuilder sb = new StringBuilder(s.Length);
                for (int i = 0; i < s.Length; i++)
                {
                    char ch = s[i];
                    char prev = sb.Length > 0 ? sb[sb.Length - 1] : '\0';
                    char next = i + 1 < s.Length ? s[i + 1] : '\0';
                    char repl = ch;
                    bool cnSide = IsChineseChar(prev) || IsChineseChar(next);
                    switch (ch)
                    {
                        case ',':
                            if (!(char.IsDigit(prev) && char.IsDigit(next)) && cnSide) repl = '，';
                            break;
                        case '.':
                            if (!(char.IsDigit(prev) && char.IsDigit(next))
                                && !(IsAsciiLetter(prev) || IsAsciiLetter(next)) && cnSide) repl = '。';
                            break;
                        case '!':
                            if (cnSide) repl = '！';
                            break;
                        case '?':
                            if (cnSide) repl = '？';
                            break;
                        case ':':
                            if (!(char.IsDigit(prev) && char.IsDigit(next)) && cnSide) repl = '：';
                            break;
                        case ';':
                            if (cnSide) repl = '；';
                            break;
                        case '(':
                            if (cnSide) repl = '（';
                            break;
                        case ')':
                            if (cnSide) repl = '）';
                            break;
                    }
                    if (repl != ch) st.Punctuation++;
                    sb.Append(repl);
                }
                s = sb.ToString();
                s = FullPunctBeforeSpaceRegex.Replace(s, delegate(Match m)
                {
                    st.Spaces++;
                    return "";
                });
                s = FullPunctAfterSpaceRegex.Replace(s, delegate(Match m)
                {
                    st.Spaces++;
                    return "";
                });
            }

            if (trimOuter) s = s.Trim(' ', '\t', '\r', '\n');
            stats = st;
            return s;
        }

        private static string TrimUrlEnds(string url)
        {
            if (string.IsNullOrEmpty(url)) return "";
            int end = url.Length;
            while (end > 0 && UrlTrailingChars.IndexOf(url[end - 1]) >= 0) end--;
            return end == url.Length ? url : url.Substring(0, end);
        }

        private static bool IsEnglishGibberish(string token)
        {
            if (string.IsNullOrEmpty(token)) return false;
            bool allUpper = true;
            for (int i = 0; i < token.Length; i++)
            {
                if (char.IsLetter(token[i]) && !char.IsUpper(token[i])) { allUpper = false; break; }
            }
            if (allUpper) return false;
            int vowels = 0;
            int consRun = 0;
            int maxConsRun = 0;
            for (int i = 0; i < token.Length; i++)
            {
                char c = char.ToLowerInvariant(token[i]);
                if (c == 'a' || c == 'e' || c == 'i' || c == 'o' || c == 'u' || c == 'y')
                {
                    vowels++;
                    consRun = 0;
                }
                else
                {
                    consRun++;
                    if (consRun > maxConsRun) maxConsRun = consRun;
                }
            }
            if (vowels == 0 && token.Length >= 4) return true;
            if (maxConsRun >= 6) return true;
            if (token.Length >= 10 && vowels * 100 < token.Length * 16) return true;
            return false;
        }

        private static bool IsAsciiLetter(char ch)
        {
            return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
        }

        private static bool IsChineseChar(char ch)
        {
            if (ch >= '\u4E00' && ch <= '\u9FFF') return true;
            return "，。！？；：、（）【】《》「」『』“”‘’".IndexOf(ch) >= 0;
        }
    }

    /// <summary>批量将支持格式的文档正文转换为适合阅读的 UTF-8 简体中文（文本、Word、Excel、PowerPoint、OpenDocument）。</summary>
    public static class DocumentBatchModifier
    {
        private static readonly HashSet<string> TextExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".txt", ".md", ".markdown", ".csv"
        };

        private static readonly HashSet<string> ZipExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".docx", ".docm", ".dotx", ".xlsx", ".xlsm", ".pptx", ".pptm", ".odt", ".ods", ".odp"
        };

        public static bool IsModifiableDocument(string path)
        {
            string ext = Path.GetExtension(path ?? "");
            return TextExts.Contains(ext) || ZipExts.Contains(ext);
        }

        private static void EnumerateDocuments(string root, List<string> files, CancellationToken ct)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                string cur = stack.Pop();
                string[] fs = null;
                try { fs = Directory.GetFiles(cur); }
                catch { fs = null; }
                if (fs != null)
                {
                    foreach (string f in fs)
                    {
                        ct.ThrowIfCancellationRequested();
                        string name = Path.GetFileName(f);
                        if (name.StartsWith("~$") || name.StartsWith("~ruing_")) continue;
                        if (DocumentBatchRenamer.IsSupportedDocument(f)) files.Add(f);
                    }
                }
                string[] dirs = null;
                try { dirs = Directory.GetDirectories(cur); }
                catch { dirs = null; }
                if (dirs != null)
                {
                    foreach (string d in dirs)
                    {
                        try
                        {
                            FileAttributes attr = File.GetAttributes(d);
                            if ((attr & FileAttributes.ReparsePoint) != 0) continue;
                        }
                        catch { continue; }
                        stack.Push(d);
                    }
                }
            }
            files.Sort(StringComparer.OrdinalIgnoreCase);
        }

        public static DocModifyPlan Scan(string root, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            DocModifyPlan plan = new DocModifyPlan();
            plan.RootFolder = root;

            if (status != null) status.Report("正在枚举文档文件，准备调用豆包 AI 分析内容…");
            List<string> files = new List<string>();
            EnumerateDocuments(root, files, ct);
            int total = files.Count;
            for (int i = 0; i < total; i++)
            {
                ct.ThrowIfCancellationRequested();
                string path = files[i];
                DocModifyItem item = new DocModifyItem();
                item.FullPath = path;
                item.FileName = Path.GetFileName(path);
                try { item.Folder = Path.GetDirectoryName(path) ?? ""; }
                catch { item.Folder = ""; }
                item.Supported = IsModifiableDocument(path);
                if (status != null)
                    status.Report(string.Format("正在调用豆包 AI 分析文档 {0}/{1}：{2}", i + 1, total, item.FileName));
                if (!item.Supported)
                {
                    item.Note = "暂不支持修改该格式";
                    item.Preview = item.Note;
                }
                else
                {
                    try
                    {
                        AnalyzeFile(path, item);
                        if (item.NeedsNormalization)
                        {
                            item.Preview = item.ConversionNote;
                            item.Note = item.ConversionNote;
                        }
                        else
                        {
                            if (string.Equals(Path.GetExtension(item.FullPath), ".csv", StringComparison.OrdinalIgnoreCase))
                                item.Note = "CSV 数据文件仅执行编码与繁体转换，保留逗号分隔与字段内容";
                            else
                                item.Note = "已是规范简体中文，豆包 AI 未发现需要清理的内容";
                            item.Preview = item.Note;
                        }
                    }
                    catch (Exception ex)
                    {
                        item.Supported = false;
                        item.Note = "无法读取：" + ex.Message;
                        item.Preview = item.Note;
                    }
                }
                plan.Items.Add(item);
                if (progress != null)
                {
                    int pct = total == 0 ? 100 : (int)Math.Round((i + 1) * 100.0 / total);
                    progress.Report(Math.Max(0, Math.Min(100, pct)));
                }
            }
            return plan;
        }

        public static DocModifyResult Execute(DocModifyPlan plan, List<DocModifyItem> selected, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            DocModifyResult result = new DocModifyResult();
            if (plan == null) return result;
            if (selected == null) selected = new List<DocModifyItem>();
            int total = selected.Count;
            for (int i = 0; i < total; i++)
            {
                if (ct.IsCancellationRequested)
                {
                    result.Cancelled = true;
                    break;
                }
                DocModifyItem item = selected[i];
                if (status != null)
                    status.Report(string.Format("正在调用豆包 AI 清理并保存文档 {0}/{1}：{2}", i + 1, total, item.FileName));
                try
                {
                    if (!File.Exists(item.FullPath)) throw new FileNotFoundException("文件不存在", item.FullPath);
                    ModifyFile(item.FullPath);
                    result.NormalizedDocuments++;
                    result.Modified.Add(item.FullPath);
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.Failed.Add(item.FullPath);
                    if (result.Errors.Count < 20)
                        result.Errors.Add(item.FileName + "：" + ex.Message);
                }
                if (progress != null)
                {
                    int pct = total == 0 ? 100 : (int)Math.Round((i + 1) * 100.0 / total);
                    progress.Report(Math.Max(0, Math.Min(100, pct)));
                }
            }
            if (result.Failed.Count > 0) result.Success = false;
            return result;
        }

        private static void AnalyzeFile(string path, DocModifyItem item)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (TextExts.Contains(ext))
            {
                TextFileData data = LoadTextFileData(path);
                if (item != null)
                {
                    item.DetectedEncoding = data.EncodingName;
                    item.NeedsEncodingConversion = data.NeedsEncodingConversion;
                    item.NeedsSimplifiedConversion = data.NeedsSimplifiedConversion;
                    item.NeedsAiCleanup = data.NeedsAiCleanup;
                    item.ConversionNote = data.ConversionNote;
                }
            }
            else if (ZipExts.Contains(ext))
            {
                OfficeNormalizeSummary summary = null;
                ProcessZipNormalize(path, ext, false, out summary);
                if (item != null)
                {
                    item.DetectedEncoding = "UTF-8（Office）";
                    if (summary != null)
                    {
                        item.NeedsSimplifiedConversion = summary.TraditionalChanges > 0;
                        item.NeedsAiCleanup = summary.AiStats.HasChanges;
                        item.ConversionNote = BuildFullConversionNote(item.DetectedEncoding,
                            false, item.NeedsSimplifiedConversion, summary.AiStats.BuildSummary());
                        if (!string.IsNullOrEmpty(summary.Preview)) item.Preview = summary.Preview;
                    }
                }
            }
        }

        private static void ModifyFile(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (TextExts.Contains(ext))
            {
                TextFileData data = LoadTextFileData(path);
                if (data.NeedsEncodingConversion || data.NeedsSimplifiedConversion || data.NeedsAiCleanup)
                {
                    File.WriteAllText(path, data.NormalizedText, data.WriteEncoding);
                }
            }
            else if (ZipExts.Contains(ext))
            {
                OfficeNormalizeSummary summary = null;
                ProcessZipNormalize(path, ext, true, out summary);
            }
        }

        private class TextFileData
        {
            public string RawText = "";
            public string NormalizedText = "";
            public string EncodingName = "";
            public string ConversionNote = "";
            public bool NeedsEncodingConversion = false;
            public bool NeedsSimplifiedConversion = false;
            public bool NeedsAiCleanup = false;
            public DocumentAiCleanStats AiStats = new DocumentAiCleanStats();
            public Encoding WriteEncoding = new UTF8Encoding(false);
        }

        private static readonly HashSet<char> CommonSimplifiedChars = new HashSet<char>(
            "的一是在不了有和人这中大为上个国我以要他时来用们生到作地于出就分对成会可主发年动同工也能下过子说产种面而方后多定行学法所民得经十三之进着等部度家电力里如水化高自二理起小物现实加量都两体制机当使点从业本去把性好应开它合还因由其些然前外天政四日那社义事平形相全表间样与关各重新线内数正心反你明看原又么利比或但质气第向道命此变条只没结解问意建月公无系军很情者最立代想已通并提直题党程展五果料象员革位入常文总次品式活设及管特件长求老头基资边流路级少图山统接知较将组见计别她手角期根论运农指几九区强放决西被干做必战先回则任取据处队南给色光门即保治北造百规热领七海口东导器压志世金增争济阶油思术极交受联什认六共权收证改清己美再采转更单风切打白教速花带安场身车例真务具万每目至达走积示议声报斗完类八离华名确才科张信马节话米整空元况今集温传土许步群广石记需段研界拉林律叫且究观越织装影算低持音众书布复容儿须际商非验连断深难近矿千周委素技备半办青省列习响约支般史感劳便团往酸历市克何除消构府称太准精值号率族维划选标写存候毛亲快效斯院查江型眼王按格养易置派层片始却专状育厂京识适属圆包火住调满县局照参红细引听该铁价严龙飞".ToCharArray());

        private static TextFileData LoadTextFileData(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            TextFileData data = new TextFileData();
            string raw = "";
            if (bytes.Length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xFE && bytes[2] == 0x00 && bytes[3] == 0x00)
            {
                raw = new UTF32Encoding(false, false).GetString(bytes, 4, bytes.Length - 4);
                data.EncodingName = "UTF-32 LE";
                data.NeedsEncodingConversion = true;
                data.WriteEncoding = new UTF8Encoding(true);
            }
            else if (bytes.Length >= 4 && bytes[0] == 0x00 && bytes[1] == 0x00 && bytes[2] == 0xFE && bytes[3] == 0xFF)
            {
                raw = new UTF32Encoding(true, false).GetString(bytes, 4, bytes.Length - 4);
                data.EncodingName = "UTF-32 BE";
                data.NeedsEncodingConversion = true;
                data.WriteEncoding = new UTF8Encoding(true);
            }
            else if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                raw = new UTF8Encoding(false).GetString(bytes, 3, bytes.Length - 3);
                data.EncodingName = "UTF-8";
                data.NeedsEncodingConversion = false;
                data.WriteEncoding = new UTF8Encoding(true);
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            {
                raw = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
                data.EncodingName = "UTF-16 LE";
                data.NeedsEncodingConversion = true;
                data.WriteEncoding = new UTF8Encoding(true);
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            {
                raw = Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
                data.EncodingName = "UTF-16 BE";
                data.NeedsEncodingConversion = true;
                data.WriteEncoding = new UTF8Encoding(true);
            }
            else
            {
                string utf8Text;
                if (TryDecodeStrictUtf8(bytes, out utf8Text))
                {
                    raw = utf8Text;
                    data.EncodingName = "UTF-8";
                    data.NeedsEncodingConversion = false;
                    data.WriteEncoding = new UTF8Encoding(false);
                }
                else
                {
                    Encoding enc;
                    string encName;
                    DetectLegacyEncoding(bytes, out enc, out encName);
                    raw = enc.GetString(bytes);
                    data.EncodingName = encName;
                    data.NeedsEncodingConversion = true;
                    data.WriteEncoding = new UTF8Encoding(true);
                }
            }

            data.RawText = raw;
            string simplified = DocumentBatchRenamer.ToSimplifiedChinese(raw);
            data.NeedsSimplifiedConversion = !string.Equals(simplified, raw, StringComparison.Ordinal);
            bool isCsv = string.Equals(Path.GetExtension(path), ".csv", StringComparison.OrdinalIgnoreCase);
            if (isCsv)
            {
                // CSV 属于结构化数据，保留半角逗号分隔符与字段内容，仅做编码与繁体转换
                data.NormalizedText = simplified;
                data.ConversionNote = BuildConversionNote(data.EncodingName,
                    data.NeedsEncodingConversion, data.NeedsSimplifiedConversion);
            }
            else
            {
                DocumentAiCleanContext ctx = DoubaoDocumentAiCleaner.BuildContext(new string[] { simplified });
                DocumentAiCleanStats aiStats;
                string cleaned = DoubaoDocumentAiCleaner.Clean(simplified, ctx, true, out aiStats);
                data.AiStats = aiStats;
                data.NeedsAiCleanup = !string.Equals(simplified, cleaned, StringComparison.Ordinal);
                data.NormalizedText = cleaned;
                data.ConversionNote = BuildFullConversionNote(data.EncodingName,
                    data.NeedsEncodingConversion, data.NeedsSimplifiedConversion, aiStats.BuildSummary());
            }
            return data;
        }

        private static bool TryDecodeStrictUtf8(byte[] bytes, out string text)
        {
            text = "";
            try
            {
                UTF8Encoding strict = new UTF8Encoding(false, true);
                string value = strict.GetString(bytes);
                if (value.IndexOf('\0') >= 0) return false;
                text = value;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void DetectLegacyEncoding(byte[] bytes, out Encoding bestEncoding, out string bestName)
        {
            List<Encoding> candidates = new List<Encoding>();
            List<string> names = new List<string>();
            AddEncodingCandidate(candidates, names, Encoding.Unicode, "UTF-16 LE");
            AddEncodingCandidate(candidates, names, Encoding.BigEndianUnicode, "UTF-16 BE");
            AddEncodingCandidate(candidates, names, GetEncodingSafe(936), "GBK");
            AddEncodingCandidate(candidates, names, GetEncodingSafe(54936), "GB18030");
            AddEncodingCandidate(candidates, names, GetEncodingSafe(950), "Big5");
            AddEncodingCandidate(candidates, names, GetEncodingSafe(1252), "Windows-1252");

            int evenZeros = 0;
            int oddZeros = 0;
            int sample = Math.Min(bytes.Length, 4096);
            for (int i = 0; i < sample; i++)
            {
                if (bytes[i] == 0)
                {
                    if ((i & 1) == 0) evenZeros++;
                    else oddZeros++;
                }
            }

            int bestScore = int.MinValue;
            bestEncoding = null;
            bestName = "";
            for (int i = 0; i < candidates.Count; i++)
            {
                string decoded;
                try { decoded = candidates[i].GetString(bytes); }
                catch { continue; }
                string simplified = DocumentBatchRenamer.ToSimplifiedChinese(decoded);
                int score = ScoreChineseText(simplified);
                if (names[i] == "UTF-16 LE" && oddZeros > evenZeros * 3 && oddZeros > sample / 12) score += 30;
                if (names[i] == "UTF-16 BE" && evenZeros > oddZeros * 3 && evenZeros > sample / 12) score += 30;
                if (score > bestScore)
                {
                    bestScore = score;
                    bestEncoding = candidates[i];
                    bestName = names[i];
                }
            }
            if (bestEncoding == null)
            {
                bestEncoding = Encoding.Default;
                bestName = "ANSI";
            }
        }

        private static void AddEncodingCandidate(List<Encoding> list, List<string> names, Encoding enc, string name)
        {
            if (enc == null) return;
            list.Add(enc);
            names.Add(name);
        }

        private static Encoding GetEncodingSafe(int codePage)
        {
            try { return Encoding.GetEncoding(codePage); }
            catch { return null; }
        }

        private static int ScoreChineseText(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int score = 0;
            int bad = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\uFFFD' || ch == '\0') { bad++; continue; }
                if (ch == '\r' || ch == '\n' || ch == '\t') { score++; continue; }
                if (ch < 0x20) { bad++; continue; }
                if (ch >= 0x4E00 && ch <= 0x9FFF)
                {
                    score += CommonSimplifiedChars.Contains(ch) ? 6 : 1;
                }
                else if ((ch >= 0x3000 && ch <= 0x303F) || (ch >= 0xFF00 && ch <= 0xFFEF))
                {
                    score += 2;
                }
                else if (char.IsLetterOrDigit(ch) || char.IsPunctuation(ch) || char.IsSymbol(ch) || ch == ' ')
                {
                    score++;
                }
                else
                {
                    score -= 2;
                }
            }
            return score - bad * 20;
        }

        private static string BuildConversionNote(string encodingName, bool encodingConvert, bool simplifiedConvert)
        {
            if (encodingConvert && simplifiedConvert)
                return "检测到 " + encodingName + " 编码及繁体中文，将转为 UTF-8 简体中文文档";
            if (encodingConvert)
                return "检测到 " + encodingName + " 编码，将转为 UTF-8 简体中文文档";
            if (simplifiedConvert)
                return "检测到繁体中文，将转为简体中文文档";
            return "";
        }

        private static string BuildFullConversionNote(string encodingName, bool encodingConvert, bool simplifiedConvert, string aiSummary)
        {
            string baseNote = BuildConversionNote(encodingName, encodingConvert, simplifiedConvert);
            if (string.IsNullOrEmpty(aiSummary)) return baseNote;
            string aiPart = "豆包 AI 检测到" + aiSummary + "，将自动清理";
            if (string.IsNullOrEmpty(baseNote)) return aiPart;
            return baseNote + "；同时" + aiPart;
        }

        private class OfficeNormalizeSummary
        {
            public int ChangedNodes = 0;
            public int TraditionalChanges = 0;
            public DocumentAiCleanStats AiStats = new DocumentAiCleanStats();
            public string Preview = "";
        }

        private static void ProcessZipNormalize(string path, string ext, bool apply, out OfficeNormalizeSummary summary)
        {
            summary = new OfficeNormalizeSummary();
            FileShare share = apply ? FileShare.None : FileShare.Read;
            FileAccess access = apply ? FileAccess.ReadWrite : FileAccess.Read;
            using (FileStream fs = new FileStream(path, FileMode.Open, access, share))
            using (ZipArchive zip = new ZipArchive(fs, apply ? ZipArchiveMode.Update : ZipArchiveMode.Read))
            {
                List<ZipArchiveEntry> entries = new List<ZipArchiveEntry>();
                foreach (ZipArchiveEntry e in zip.Entries)
                {
                    if (IsTargetXmlEntry(ext, e.FullName)) entries.Add(e);
                }
                foreach (ZipArchiveEntry e in entries)
                {
                    byte[] bytes = ReadZipEntryBytes(e);
                    if (bytes == null || bytes.Length == 0) continue;
                    XmlDocument doc = new XmlDocument();
                    doc.PreserveWhitespace = true;
                    using (MemoryStream ms = new MemoryStream(bytes))
                    {
                        doc.Load(ms);
                    }
                    int beforeChanged = summary.ChangedNodes;
                    NormalizeDocumentXml(doc, ext, apply, summary);
                    int cnt = summary.ChangedNodes - beforeChanged;
                    if (apply && cnt > 0)
                    {
                        byte[] outBytes = SaveXmlBytes(doc);
                        using (Stream s = e.Open())
                        {
                            try { s.SetLength(0); } catch { }
                            s.Write(outBytes, 0, outBytes.Length);
                        }
                    }
                }
            }
        }

        private static void NormalizeDocumentXml(XmlDocument doc, string ext, bool apply, OfficeNormalizeSummary summary)
        {
            List<List<XmlNode>> groups = new List<List<XmlNode>>();
            CollectDocumentGroups(doc, ext, groups);
            if (groups.Count == 0) return;

            List<string> texts = new List<string>();
            for (int gi = 0; gi < groups.Count; gi++)
            {
                List<XmlNode> group = groups[gi];
                for (int i = 0; i < group.Count; i++)
                    texts.Add(GetNodeText(group[i]) ?? "");
            }
            DocumentAiCleanContext ctx = DoubaoDocumentAiCleaner.BuildContext(texts);
            for (int gi = 0; gi < groups.Count; gi++)
                NormalizeNodeGroup(groups[gi], ctx, apply, summary);
        }

        private static void CollectDocumentGroups(XmlDocument doc, string ext, List<List<XmlNode>> groups)
        {
            if (ext == ".docx" || ext == ".docm" || ext == ".dotx" || ext == ".pptx" || ext == ".pptm")
            {
                CollectElementGroupNodes(doc, new string[] { "p" }, new string[] { "t" }, groups);
            }
            else if (ext == ".xlsx" || ext == ".xlsm")
            {
                CollectElementGroupNodes(doc, new string[] { "si" }, new string[] { "t" }, groups);
                CollectElementGroupNodes(doc, new string[] { "is" }, new string[] { "t" }, groups);
            }
            else if (ext == ".odt" || ext == ".ods" || ext == ".odp")
            {
                XmlNodeList all = doc.GetElementsByTagName("*");
                foreach (XmlNode n in all)
                {
                    XmlElement el = n as XmlElement;
                    if (el != null && (el.LocalName == "p" || el.LocalName == "h"))
                    {
                        List<XmlNode> local = new List<XmlNode>();
                        CollectTextNodes(el, local);
                        if (local.Count > 0) groups.Add(local);
                    }
                }
            }
        }

        private static void CollectElementGroupNodes(XmlDocument doc, string[] groupNames, string[] textNames, List<List<XmlNode>> groups)
        {
            XmlNodeList all = doc.GetElementsByTagName("*");
            foreach (XmlNode n in all)
            {
                XmlElement el = n as XmlElement;
                if (el == null || !ContainsLocalName(groupNames, el.LocalName)) continue;
                List<XmlNode> local = new List<XmlNode>();
                CollectDescendantElements(el, textNames, local);
                if (local.Count > 0) groups.Add(local);
            }
        }

        private static void NormalizeNodeGroup(List<XmlNode> nodes, DocumentAiCleanContext ctx, bool apply, OfficeNormalizeSummary summary)
        {
            int n = nodes.Count;
            if (n == 0) return;
            string[] originals = new string[n];
            string[] processed = new string[n];
            DocumentAiCleanStats groupStats = new DocumentAiCleanStats();
            for (int i = 0; i < n; i++)
            {
                string text = GetNodeText(nodes[i]) ?? "";
                originals[i] = text;
                if (text.Length == 0)
                {
                    processed[i] = "";
                    continue;
                }
                string simplified = DocumentBatchRenamer.ToSimplifiedChinese(text);
                if (!string.Equals(text, simplified, StringComparison.Ordinal))
                    summary.TraditionalChanges++;
                DocumentAiCleanStats nodeStats;
                processed[i] = DoubaoDocumentAiCleaner.Clean(simplified, ctx, false, out nodeStats);
                groupStats.Add(nodeStats);
            }

            // 同一段落跨 run 的空格：按中文语境去除边界多余空格
            for (int i = 0; i < n - 1; i++)
            {
                if (processed[i].Length == 0) continue;
                int j = i + 1;
                while (j < n && processed[j].Length == 0) j++;
                if (j >= n) break;
                string left = processed[i];
                string right = processed[j];
                char leftLast = left[left.Length - 1];
                char rightFirst = right[0];
                char rightNonWs = FirstNonSpaceChar(right);
                char leftNonWs = LastNonSpaceChar(left);
                if ((leftLast == ' ' || leftLast == '\t')
                    && (IsCjkBoundaryChar(rightNonWs) || (leftNonWs != '\0' && IsCjkBoundaryChar(leftNonWs))))
                {
                    int end = left.Length - 1;
                    while (end >= 0 && (left[end] == ' ' || left[end] == '\t')) end--;
                    processed[i] = end >= 0 ? left.Substring(0, end + 1) : "";
                    groupStats.Spaces++;
                    left = processed[i];
                }
                right = processed[j];
                if (right.Length > 0 && (rightFirst == ' ' || rightFirst == '\t'))
                {
                    char leftEnd = left.Length > 0 ? left[left.Length - 1] : '\0';
                    if (leftEnd == ' ' || leftEnd == '\t'
                        || IsCjkBoundaryChar(leftEnd) || IsCjkBoundaryChar(rightNonWs))
                    {
                        int start = 0;
                        while (start < right.Length && (right[start] == ' ' || right[start] == '\t')) start++;
                        processed[j] = right.Substring(start);
                        groupStats.Spaces++;
                    }
                }
            }

            summary.AiStats.Add(groupStats);
            for (int i = 0; i < n; i++)
            {
                if (string.Equals(originals[i], processed[i], StringComparison.Ordinal)) continue;
                summary.ChangedNodes++;
                if (summary.Preview.Length == 0)
                {
                    string note = groupStats.BuildSummary();
                    summary.Preview = BuildSimplifiedSnippet(originals[i], processed[i]);
                    if (!string.IsNullOrEmpty(note))
                        summary.Preview = "【" + note + "】" + summary.Preview;
                }
                if (apply) SetNodeText(nodes[i], processed[i]);
            }
        }

        private static char FirstNonSpaceChar(string text)
        {
            if (text == null) return '\0';
            for (int i = 0; i < text.Length; i++)
                if (text[i] != ' ' && text[i] != '\t') return text[i];
            return '\0';
        }

        private static char LastNonSpaceChar(string text)
        {
            if (text == null) return '\0';
            for (int i = text.Length - 1; i >= 0; i--)
                if (text[i] != ' ' && text[i] != '\t') return text[i];
            return '\0';
        }

        private static bool IsCjkBoundaryChar(char ch)
        {
            if (ch >= '\u4E00' && ch <= '\u9FFF') return true;
            return "，。！？；：、（）【】《》「」『』“”‘’".IndexOf(ch) >= 0;
        }

        private static string BuildSimplifiedSnippet(string original, string simplified)
        {
            if (string.IsNullOrEmpty(simplified)) return "";
            int idx = 0;
            int limit = Math.Min(original.Length, simplified.Length);
            while (idx < limit && original[idx] == simplified[idx]) idx++;
            int left = Math.Max(0, idx - 12);
            int right = Math.Min(simplified.Length, idx + 24);
            string snippet = simplified.Substring(left, right - left).Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
            return "…" + snippet + "…";
        }

        private static bool IsTargetXmlEntry(string ext, string entryName)
        {
            string name = (entryName ?? "").Replace('\\', '/').TrimStart('/').ToLowerInvariant();
            if (ext == ".docx" || ext == ".docm" || ext == ".dotx")
                return Regex.IsMatch(name, @"^word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$");
            if (ext == ".pptx" || ext == ".pptm")
                return Regex.IsMatch(name, @"^ppt/(?:slides/slide|notesSlides/notesSlide)\d+\.xml$");
            if (ext == ".xlsx" || ext == ".xlsm")
                return name == "xl/sharedstrings.xml" || Regex.IsMatch(name, @"^xl/worksheets/sheet\d+\.xml$");
            if (ext == ".odt" || ext == ".ods" || ext == ".odp") return name == "content.xml";
            return false;
        }

        private static byte[] ReadZipEntryBytes(ZipArchiveEntry entry)
        {
            using (Stream s = entry.Open())
            using (MemoryStream ms = new MemoryStream())
            {
                byte[] buf = new byte[8192];
                int n;
                while ((n = s.Read(buf, 0, buf.Length)) > 0) ms.Write(buf, 0, n);
                return ms.ToArray();
            }
        }

        private static byte[] SaveXmlBytes(XmlDocument doc)
        {
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.Encoding = new UTF8Encoding(false);
            settings.Indent = false;
            settings.OmitXmlDeclaration = false;
            settings.NewLineHandling = NewLineHandling.None;
            using (MemoryStream ms = new MemoryStream())
            using (XmlWriter w = XmlWriter.Create(ms, settings))
            {
                doc.Save(w);
                w.Flush();
                return ms.ToArray();
            }
        }

        private static bool ContainsLocalName(string[] names, string localName)
        {
            if (names == null) return false;
            for (int i = 0; i < names.Length; i++)
                if (string.Equals(names[i], localName, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static void CollectDescendantElements(XmlNode node, string[] names, List<XmlNode> result)
        {
            foreach (XmlNode child in node.ChildNodes)
            {
                XmlElement el = child as XmlElement;
                if (el != null)
                {
                    if (ContainsLocalName(names, el.LocalName)) result.Add(el);
                    CollectDescendantElements(el, names, result);
                }
            }
        }

        private static void CollectTextNodes(XmlNode node, List<XmlNode> result)
        {
            foreach (XmlNode child in node.ChildNodes)
            {
                if (child.NodeType == XmlNodeType.Text || child.NodeType == XmlNodeType.CDATA) result.Add(child);
                else CollectTextNodes(child, result);
            }
        }

        private static string GetNodeText(XmlNode node)
        {
            if (node == null) return "";
            if (node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA) return node.Value ?? "";
            return node.InnerText ?? "";
        }

        private static void SetNodeText(XmlNode node, string text)
        {
            if (node == null) return;
            string val = text ?? "";
            if (node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA) node.Value = val;
            else node.InnerText = val;
        }

    }

    /// <summary>扫描并清理指定目录下的空文件夹（仅含空子文件夹的目录也视为空文件夹）。</summary>
    public static class EmptyFolderCleaner
    {
        private class DirNode
        {
            public string Path;
            public int Depth;
            public bool HasFiles;
            public bool Blocked;
            public List<string> Children = new List<string>();
        }

        public static EmptyFolderPlan Scan(string root, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            EmptyFolderPlan plan = new EmptyFolderPlan();
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root)) return plan;
            string rootNorm = Path.GetFullPath(root).TrimEnd('\\');
            if (rootNorm.Length == 2 && rootNorm[1] == ':') rootNorm += "\\";
            plan.Root = rootNorm;

            if (status != null) status.Report("正在扫描文件夹…");
            if (progress != null) progress.Report(0);

            DirNode rootNode = new DirNode();
            rootNode.Path = rootNorm;
            rootNode.Depth = 0;
            Stack<DirNode> stack = new Stack<DirNode>();
            stack.Push(rootNode);
            List<DirNode> allNodes = new List<DirNode>();

            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                DirNode node = stack.Pop();
                allNodes.Add(node);
                if (status != null && (allNodes.Count == 1 || allNodes.Count % 20 == 0))
                    status.Report("正在扫描文件夹（" + allNodes.Count.ToString() + "）：" + node.Path);

                try
                {
                    string[] files = Directory.GetFiles(node.Path);
                    if (files != null && files.Length > 0) node.HasFiles = true;
                }
                catch
                {
                    node.Blocked = true;
                }

                string[] dirs = null;
                try { dirs = Directory.GetDirectories(node.Path); }
                catch { node.Blocked = true; }

                if (dirs == null) continue;
                Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
                foreach (string d0 in dirs)
                {
                    ct.ThrowIfCancellationRequested();
                    string d = d0;
                    try
                    {
                        FileAttributes attr = File.GetAttributes(d);
                        if ((attr & FileAttributes.ReparsePoint) != 0
                            || (attr & FileAttributes.System) != 0
                            || (attr & FileAttributes.Hidden) != 0)
                        {
                            // 跳过链接目录及隐藏/系统目录，并阻止把其父目录误判为空文件夹
                            node.Blocked = true;
                            continue;
                        }
                        string full = Path.GetFullPath(d);
                        node.Children.Add(full);
                        DirNode child = new DirNode();
                        child.Path = full;
                        child.Depth = node.Depth + 1;
                        stack.Push(child);
                    }
                    catch
                    {
                        node.Blocked = true;
                    }
                }
            }

            plan.ScannedDirectoryCount = Math.Max(0, allNodes.Count - 1);
            if (allNodes.Count <= 1)
            {
                if (progress != null) progress.Report(100);
                if (status != null) status.Report("扫描完成：未发现子文件夹。");
                return plan;
            }

            if (status != null) status.Report(string.Format("共扫描 {0} 个子文件夹，正在判断空白文件夹…", plan.ScannedDirectoryCount));
            Dictionary<string, bool> emptyMap = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            int total = allNodes.Count;
            for (int i = total - 1; i >= 0; i--)
            {
                ct.ThrowIfCancellationRequested();
                DirNode node = allNodes[i];
                bool isEmpty = !node.HasFiles && !node.Blocked;
                if (isEmpty)
                {
                    foreach (string child in node.Children)
                    {
                        bool childEmpty;
                        if (!emptyMap.TryGetValue(child, out childEmpty) || !childEmpty)
                        {
                            isEmpty = false;
                            break;
                        }
                    }
                }
                emptyMap[node.Path] = isEmpty;
                if (node.Depth > 0 && isEmpty)
                {
                    EmptyFolderItem item = new EmptyFolderItem();
                    item.FullPath = node.Path;
                    item.RelativePath = GetRelativePath(rootNorm, node.Path);
                    item.Depth = node.Depth;
                    item.Note = node.Children.Count > 0 ? "仅包含空子文件夹" : "空文件夹";
                    try { item.Modified = Directory.GetLastWriteTime(node.Path); }
                    catch { item.Modified = DateTime.MinValue; }
                    plan.Items.Add(item);
                }
                if (progress != null)
                    progress.Report((int)(45 + (long)(total - i) * 55 / Math.Max(1, total)));
            }

            plan.Items.Sort(delegate(EmptyFolderItem a, EmptyFolderItem b)
            {
                return string.Compare(a.RelativePath ?? "", b.RelativePath ?? "", StringComparison.OrdinalIgnoreCase);
            });
            if (progress != null) progress.Report(100);
            if (status != null) status.Report(string.Format("扫描完成：共找到 {0} 个空白文件夹。", plan.Items.Count));
            return plan;
        }

        private static string GetRelativePath(string root, string fullPath)
        {
            string rootNorm = (root ?? "").TrimEnd('\\');
            if (rootNorm.Length == 2 && rootNorm[1] == ':') rootNorm += "\\";
            string full = fullPath ?? "";
            if (full.Length > rootNorm.Length
                && full.StartsWith(rootNorm, StringComparison.OrdinalIgnoreCase)
                && (rootNorm.EndsWith("\\") || full[rootNorm.Length] == '\\'))
            {
                string rel = full.Substring(rootNorm.Length).TrimStart('\\');
                return rel.Length > 0 ? rel : Path.GetFileName(full);
            }
            return full;
        }

        public static EmptyFolderDeleteResult Delete(List<EmptyFolderItem> items, CancellationToken ct)
        {
            EmptyFolderDeleteResult result = new EmptyFolderDeleteResult();
            if (items == null || items.Count == 0) { result.Success = true; return result; }
            List<EmptyFolderItem> work = items.Where(delegate(EmptyFolderItem x) { return x != null && !string.IsNullOrWhiteSpace(x.FullPath); })
                                              .GroupBy(delegate(EmptyFolderItem x) { return x.FullPath; }, StringComparer.OrdinalIgnoreCase)
                                              .Select(delegate(IGrouping<string, EmptyFolderItem> g) { return g.First(); })
                                              .OrderByDescending(delegate(EmptyFolderItem x) { return x.Depth; })
                                              .ThenByDescending(delegate(EmptyFolderItem x) { return x.FullPath.Length; })
                                              .ToList();
            foreach (EmptyFolderItem item in work)
            {
                ct.ThrowIfCancellationRequested();
                string path = item.FullPath;
                try
                {
                    if (!Directory.Exists(path))
                    {
                        result.Failed.Add(path + "（文件夹不存在）");
                        continue;
                    }
                    FileAttributes attr = File.GetAttributes(path);
                    if ((attr & FileAttributes.ReparsePoint) != 0)
                    {
                        result.Failed.Add(path + "（链接目录，已跳过）");
                        continue;
                    }
                    string[] entries = Directory.GetFileSystemEntries(path);
                    if (entries != null && entries.Length > 0)
                    {
                        result.Failed.Add(path + "（文件夹已不为空）");
                        continue;
                    }
                    Directory.Delete(path, false);
                    result.Deleted.Add(path);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    result.Failed.Add(path + "（" + ex.Message + "）");
                }
            }
            result.Success = result.Failed.Count == 0;
            if (!result.Success)
            {
                int take = Math.Min(10, result.Failed.Count);
                result.Error = string.Join("\r\n", result.Failed.Take(take).ToArray());
                if (result.Failed.Count > take) result.Error += "\r\n…";
            }
            return result;
        }
    }

    public static class DuplicateScanner
    {
        private static readonly string[] BadNameWords = new string[]
        {
            "副本", "拷贝", "复制", "copy", "backup", "备份", "bak", "temp", "tmp", "重复", "conflict"
        };

        private static readonly string[] BadFolderWords = new string[]
        {
            "备份", "backup", "temp", "tmp", "回收站", "recycle", "副本", "copy", "新建文件夹", "恢复", "recovered"
        };

        private static readonly string[] BadDirNameWords = new string[]
        {
            "备份", "backup", "bak", "temp", "tmp", "copy", "副本", "拷贝", "复制", "old", "新建文件夹", "重复", "恢复", "recovered"
        };

        private static readonly Regex CopySuffixRegex = new Regex(
            @"(\s*[\(（\[]\s*\d{1,3}\s*[\)）\]]\s*$)|([-_\s]+(copy|副本|bak|backup|old)\s*\d*\s*$)",
            RegexOptions.IgnoreCase);

        private static readonly Regex FolderNumSuffixRegex = new Regex(
            @"(\s*[\(（\[]\s*\d{1,3}\s*[\)）\]]\s*$)|([-_\s]+(copy|副本|bak|backup|old|new)\s*\d*\s*$)|(\s+\d{1,3}\s*$)",
            RegexOptions.IgnoreCase);

        public static ScanResult Scan(string root, bool recurse, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            ScanResult result = new ScanResult();
            List<FileEntry> all = new List<FileEntry>();
            EnumerateSafe(root, recurse, all, ct);
            ct.ThrowIfCancellationRequested();
            result.AllFiles = all;

            status.Report(string.Format("共找到 {0} 个文件，正在按文件大小初筛…", all.Count));
            progress.Report(0);

            // 只有大小相同的文件才可能是内容完全相同的重复文件
            var candidates = all.Where(f => f.Size > 0)
                                .GroupBy(f => f.Size)
                                .Where(g => g.Count() > 1)
                                .SelectMany(g => g)
                                .ToList();

            if (candidates.Count == 0)
            {
                progress.Report(100);
                return result;
            }

            int total = candidates.Count;
            int done = 0;
            ConcurrentBag<FileEntry> hashed = new ConcurrentBag<FileEntry>();

            ParallelOptions po = new ParallelOptions();
            po.MaxDegreeOfParallelism = Math.Max(2, Math.Min(Environment.ProcessorCount, 8));
            po.CancellationToken = ct;
            Parallel.ForEach(candidates, po, delegate(FileEntry f)
            {
                try
                {
                    f.Hash = ComputeHash(f.FullPath);
                    hashed.Add(f);
                }
                catch
                {
                    // 无法读取的文件跳过
                }
                int d = Interlocked.Increment(ref done);
                progress.Report((int)((long)d * 100 / total));
                if (d == total || d % 5 == 0)
                {
                    status.Report(string.Format("正在校验文件内容并检测重复：{0}/{1}", d, total));
                }
            });
            ct.ThrowIfCancellationRequested();

            var dupGroups = hashed.GroupBy(f => f.Size + "|" + f.Hash)
                                  .Where(g => g.Count() > 1)
                                  .Select(g => g.ToList())
                                  .OrderByDescending(lst => (long)(lst.Count - 1) * lst[0].Size)
                                  .ToList();

            int gid = 0;
            foreach (var list in dupGroups)
            {
                gid++;
                DupGroup g = new DupGroup();
                g.Id = gid;
                g.Size = list[0].Size;
                g.Files = list;
                foreach (FileEntry f in list) f.GroupId = gid;
                RefreshGroupKeep(g);
                result.Groups.Add(g);
            }

            result.Folders = ComputeFolderRecommendations(root, all, result.Groups);
            int recFolderCount = result.Folders.Count(x => x.IsRecommendedDelete);
            status.Report(string.Format("检测完成：共扫描 {0} 个文件，发现 {1} 组重复文件，{2} 个可删除文件夹。",
                all.Count, result.Groups.Count, recFolderCount));
            progress.Report(100);
            return result;
        }

        /// <summary>在组内根据文件名逻辑重新选出最值得保留的一份。</summary>
        public static void RefreshGroupKeep(DupGroup g)
        {
            FileEntry keep = g.Files[0];
            for (int i = 1; i < g.Files.Count; i++)
            {
                if (IsBetterKeep(g.Files[i], keep)) keep = g.Files[i];
            }
            g.Keep = keep;
            foreach (FileEntry f in g.Files)
            {
                f.IsKeep = (f == keep);
                f.IsRecommendedDelete = (f != keep);
            }
        }

        /// <summary>
        /// 文件夹级推荐逻辑：
        /// 1. 若某文件夹内的所有文件都能在文件夹之外找到内容相同的副本，则该文件夹是“全重复文件夹”，可整体删除；
        /// 2. 多个文件夹互为副本时，按文件夹名称逻辑（不含 备份/copy/副本/temp/(1) 等、名称更简洁、层级更浅）保留最值得保留的一个，其余推荐删除；
        /// 3. 父文件夹本身已满足条件时，不再重复推荐其子文件夹。
        /// </summary>
        public static List<FolderRec> ComputeFolderRecommendations(string root, List<FileEntry> files, List<DupGroup> groups)
        {
            List<FolderRec> result = new List<FolderRec>();
            if (files == null || files.Count == 0 || groups == null || groups.Count == 0) return result;

            string rootFull = Path.GetFullPath(root).TrimEnd('\\');
            Dictionary<string, List<FileEntry>> dirMap = new Dictionary<string, List<FileEntry>>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, DupGroup> fileGroup = new Dictionary<string, DupGroup>(StringComparer.OrdinalIgnoreCase);

            foreach (DupGroup g in groups)
            {
                foreach (FileEntry f in g.Files) fileGroup[f.FullPath] = g;
            }

            foreach (FileEntry f in files)
            {
                string dir = Path.GetFullPath(f.Folder).TrimEnd('\\');
                while (dir.Length > rootFull.Length && IsUnderPath(rootFull, dir))
                {
                    if (!dirMap.ContainsKey(dir)) dirMap[dir] = new List<FileEntry>();
                    dirMap[dir].Add(f);
                    string parent = Path.GetDirectoryName(dir);
                    if (parent == null || parent == dir) break;
                    dir = parent;
                }
            }

            // 第一步：找出“文件夹内所有文件在别处都有相同副本”的文件夹
            List<string> candidates = new List<string>();
            foreach (KeyValuePair<string, List<FileEntry>> kv in dirMap)
            {
                string dir = kv.Key;
                List<FileEntry> fl = kv.Value;
                if (fl.Count == 0) continue;

                bool allDuplicatedOutside = true;
                foreach (FileEntry f in fl)
                {
                    DupGroup g;
                    if (!fileGroup.TryGetValue(f.FullPath, out g)) { allDuplicatedOutside = false; break; }
                    bool hasOutside = false;
                    foreach (FileEntry other in g.Files)
                    {
                        if (!IsUnderPath(dir, other.FullPath)) { hasOutside = true; break; }
                    }
                    if (!hasOutside) { allDuplicatedOutside = false; break; }
                }
                if (allDuplicatedOutside) candidates.Add(dir);
            }

            if (candidates.Count == 0) return result;

            // 若父文件夹已是候选，去掉其子文件夹，避免重复推荐
            HashSet<string> candSet = new HashSet<string>(candidates, StringComparer.OrdinalIgnoreCase);
            List<string> topCandidates = new List<string>();
            foreach (string dir in candidates)
            {
                bool hasCandAncestor = false;
                string parent = Path.GetDirectoryName(dir);
                while (parent != null && parent.Length > rootFull.Length && IsUnderPath(rootFull, parent))
                {
                    if (candSet.Contains(parent)) { hasCandAncestor = true; break; }
                    string pp = Path.GetDirectoryName(parent);
                    if (pp == parent) break;
                    parent = pp;
                }
                if (!hasCandAncestor) topCandidates.Add(dir);
            }

            // 第二步：计算文件夹名称得分，分数越低越应删除（按“最差优先”处理，确保每份内容至少保留一个文件夹）
            List<FolderRec> recs = new List<FolderRec>();
            foreach (string dir in topCandidates)
            {
                FolderRec rec = new FolderRec();
                rec.Path = dir;
                rec.Name = Path.GetFileName(dir);
                rec.Files = dirMap[dir];
                rec.FileCount = rec.Files.Count;
                long sz = 0;
                foreach (FileEntry f in rec.Files) sz += f.Size;
                rec.TotalSize = sz;
                try { rec.Modified = Directory.GetLastWriteTime(dir); } catch { rec.Modified = DateTime.MinValue; }
                rec.Score = FolderKeepScore(dir, rootFull);
                recs.Add(rec);
            }

            recs.Sort(delegate(FolderRec a, FolderRec b)
            {
                if (a.Score != b.Score) return a.Score.CompareTo(b.Score); // 分数低（更该删）的排前面
                int t = b.Modified.CompareTo(a.Modified);                // 同为低分时，新修改的排前面优先删
                if (t != 0) return t;
                return b.Path.Length.CompareTo(a.Path.Length);
            });

            HashSet<string> deletedFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (FolderRec rec in recs)
            {
                bool canDelete = true;
                foreach (FileEntry f in rec.Files)
                {
                    DupGroup g = fileGroup[f.FullPath];
                    bool covered = false;
                    foreach (FileEntry other in g.Files)
                    {
                        if (!IsUnderPath(rec.Path, other.FullPath) && !deletedFiles.Contains(other.FullPath))
                        {
                            covered = true;
                            break;
                        }
                    }
                    if (!covered) { canDelete = false; break; }
                }
                rec.IsRecommendedDelete = canDelete;
                if (canDelete)
                {
                    foreach (FileEntry f in rec.Files) deletedFiles.Add(f.FullPath);
                }
            }

            // 展示顺序：推荐删除的在前（按可释放大小降序），保留的在后
            result = recs.OrderByDescending(r => r.IsRecommendedDelete)
                         .ThenByDescending(r => r.TotalSize)
                         .ThenBy(r => r.Path)
                         .ToList();
            return result;
        }

        private static int FolderKeepScore(string dir, string rootFull)
        {
            string name = Path.GetFileName(dir).ToLowerInvariant();
            int score = 0;

            foreach (string w in BadDirNameWords)
            {
                if (name.Contains(w)) { score -= 100; break; }
            }
            if (FolderNumSuffixRegex.IsMatch(name)) score -= 60;

            // 名字越简洁越优先保留
            score -= Math.Min(50, name.Length / 2);

            // 越靠近根目录越优先保留
            int depth = 0;
            string d = Path.GetFullPath(dir).TrimEnd('\\');
            while (d.Length > rootFull.Length && IsUnderPath(rootFull, d))
            {
                depth++;
                string p = Path.GetDirectoryName(d);
                if (p == null || p == d) break;
                d = p;
            }
            score -= Math.Min(80, depth * 10);

            return score;
        }

        private static bool IsUnderPath(string rootOrDir, string fullPath)
        {
            string r = Path.GetFullPath(rootOrDir).TrimEnd('\\');
            string p = Path.GetFullPath(fullPath).TrimEnd('\\');
            if (p.Equals(r, StringComparison.OrdinalIgnoreCase)) return true;
            return p.StartsWith(r + "\\", StringComparison.OrdinalIgnoreCase);
        }

        private static void EnumerateSafe(string root, bool recurse, List<FileEntry> list, CancellationToken ct)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(root);

            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                string dir = stack.Pop();

                string[] files = null;
                try { files = Directory.GetFiles(dir); }
                catch { files = null; }

                if (files != null)
                {
                    foreach (string p in files)
                    {
                        ct.ThrowIfCancellationRequested();
                        try
                        {
                            FileInfo fi = new FileInfo(p);
                            FileEntry e = new FileEntry();
                            e.FullPath = fi.FullName;
                            e.Name = fi.Name;
                            e.Folder = fi.DirectoryName;
                            e.Size = fi.Length;
                            e.Modified = fi.LastWriteTime;
                            e.Depth = CountDepth(root, fi.DirectoryName);
                            list.Add(e);
                        }
                        catch { }
                    }
                }

                if (recurse)
                {
                    string[] dirs = null;
                    try { dirs = Directory.GetDirectories(dir); }
                    catch { dirs = null; }

                    if (dirs != null)
                    {
                        foreach (string d in dirs)
                        {
                            try
                            {
                                FileAttributes attr = File.GetAttributes(d);
                                if ((attr & FileAttributes.ReparsePoint) != 0) continue; // 避免符号链接死循环
                                if ((attr & FileAttributes.System) != 0) continue;
                                stack.Push(d);
                            }
                            catch { }
                        }
                    }
                }
            }
        }

        private static int CountDepth(string root, string folder)
        {
            string r = Path.GetFullPath(root).TrimEnd('\\');
            string f = Path.GetFullPath(folder).TrimEnd('\\');
            if (f.Length <= r.Length) return 0;
            string rel = f.Substring(r.Length).TrimStart('\\');
            if (rel.Length == 0) return 0;
            return rel.Split('\\').Length;
        }

        private static string ComputeHash(string path)
        {
            using (SHA256 sha = SHA256.Create())
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 20))
            {
                byte[] hash = sha.ComputeHash(fs);
                return BitConverter.ToString(hash).Replace("-", "");
            }
        }

        private static bool IsBetterKeep(FileEntry a, FileEntry b)
        {
            int sa = KeepScore(a);
            int sb = KeepScore(b);
            if (sa != sb) return sa > sb;
            // 文件名得分相同时：修改时间更早的（更像原始文件）优先保留
            if (a.Modified != b.Modified) return a.Modified < b.Modified;
            return a.FullPath.Length < b.FullPath.Length;
        }

        /// <summary>
        /// 文件名逻辑评分：分数越高越应该保留。
        /// 优先保留：文件名简洁、没有“副本/拷贝/(1)/copy”等标记、不在备份/临时目录、路径层级较浅的文件。
        /// </summary>
        private static int KeepScore(FileEntry f)
        {
            string name = Path.GetFileNameWithoutExtension(f.Name).ToLowerInvariant();
            string ext = Path.GetExtension(f.Name).ToLowerInvariant();
            int score = 0;

            foreach (string w in BadNameWords)
            {
                if (name.Contains(w)) { score -= 80; break; }
            }
            if (CopySuffixRegex.IsMatch(name)) score -= 60;

            // 名字越长越可能是派生出来的副本
            score -= Math.Min(45, name.Length / 3);

            string folder = f.Folder.ToLowerInvariant();
            foreach (string w in BadFolderWords)
            {
                if (folder.Contains(w)) { score -= 100; break; }
            }

            // 越靠近根目录越优先保留
            score -= Math.Min(60, f.Depth * 6);

            // 临时/备份扩展名不优先
            if (ext == ".bak" || ext == ".tmp" || ext == ".old") score -= 120;

            return score;
        }
    }

    /// <summary>蓝色断线（虚线）风格的扫描进度条。</summary>
    public class DashedProgressBar : Control
    {
        private int minValue = 0;
        private int maxValue = 100;
        private int curValue = 0;

        public int Minimum
        {
            get { return minValue; }
            set { minValue = value; if (maxValue < minValue) maxValue = minValue; if (curValue < minValue) curValue = minValue; Invalidate(); }
        }

        public int Maximum
        {
            get { return maxValue; }
            set { maxValue = value; if (maxValue < minValue) minValue = maxValue; if (curValue > maxValue) curValue = maxValue; Invalidate(); }
        }

        public int Value
        {
            get { return curValue; }
            set
            {
                int v = value;
                if (v < minValue) v = minValue;
                if (v > maxValue) v = maxValue;
                if (v != curValue) { curValue = v; Invalidate(); }
            }
        }

        public DashedProgressBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            TabStop = false;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color parentBg = Parent != null ? Parent.BackColor : SystemColors.Control;
            g.Clear(parentBg);

            if (Width < 8 || Height < 6) return;

            Rectangle track = new Rectangle(1, 1, Width - 3, Height - 3);
            using (SolidBrush b = new SolidBrush(Color.FromArgb(238, 245, 252))) g.FillRectangle(b, track);
            using (Pen border = new Pen(Color.FromArgb(72, 142, 206), 1.4f)) g.DrawRectangle(border, track);

            int left = 4;
            int right = Width - 4;
            if (right <= left) return;

            int top = 2;
            int barH = Height - 4;
            if (barH < 4) { top = 1; barH = Height - 2; }

            float range = Math.Max(1, maxValue - minValue);
            float frac = (curValue - minValue) / range;
            if (frac < 0f) frac = 0f;
            if (frac > 1f) frac = 1f;
            int progRight = left + (int)Math.Round((right - left) * frac);

            int dashW = Math.Max(6, barH * 2);
            int gap = Math.Max(2, barH / 4);
            Color baseColor = Color.Transparent;
            Color activeColor = Color.FromArgb(72, 142, 206);

            int x = left;
            while (x < right - 2)
            {
                int w = Math.Min(dashW, right - x);
                if (w < 3) break;
                DrawDash(g, new Rectangle(x, top, w, barH), baseColor);
                if (progRight > x)
                {
                    int visW = Math.Min(w, progRight - x);
                    if (visW >= 2)
                    {
                        System.Drawing.Region oldClip = g.Clip;
                        g.SetClip(new Rectangle(x, top, visW, barH), System.Drawing.Drawing2D.CombineMode.Intersect);
                        DrawDash(g, new Rectangle(x, top, w, barH), activeColor);
                        g.Clip = oldClip;
                    }
                }
                x += dashW + gap;
            }
        }

        private static void DrawDash(Graphics g, Rectangle r, Color c)
        {
            using (SolidBrush b = new SolidBrush(c))
            {
                g.FillRectangle(b, r);
            }
        }
    }

    /// <summary>按钮按下时的轻量级键鼠音效（内存 WAV，无需外部文件）。</summary>
    internal static class UiSound
    {
        [DllImport("winmm.dll", SetLastError = true)]
        private static extern bool PlaySound(IntPtr pszSound, IntPtr hmod, uint fdwSound);

        private const uint SND_ASYNC = 0x0001;
        private const uint SND_NODEFAULT = 0x0002;
        private const uint SND_MEMORY = 0x0004;
        private static IntPtr mousePtr = IntPtr.Zero;
        private static IntPtr keyPtr = IntPtr.Zero;

        static UiSound()
        {
            try
            {
                byte[] mouseWav = BuildClickWav(2100.0, 1050.0, 0.045, 130.0, 0.090);
                byte[] keyWav = BuildClickWav(1100.0, 2200.0, 0.060, 85.0, 0.096);
                mousePtr = AllocWav(mouseWav);
                keyPtr = AllocWav(keyWav);
            }
            catch { }
        }

        public static void PlayMouse() { Play(mousePtr); }
        public static void PlayKeyboard() { Play(keyPtr); }

        private static void Play(IntPtr p)
        {
            if (p == IntPtr.Zero) return;
            try { PlaySound(p, IntPtr.Zero, SND_MEMORY | SND_ASYNC | SND_NODEFAULT); }
            catch { }
        }

        private static IntPtr AllocWav(byte[] data)
        {
            IntPtr p = Marshal.AllocHGlobal(data.Length);
            Marshal.Copy(data, 0, p, data.Length);
            return p;
        }

        private static void WriteInt(byte[] b, int off, int v)
        {
            b[off] = (byte)(v & 0xff);
            b[off + 1] = (byte)((v >> 8) & 0xff);
            b[off + 2] = (byte)((v >> 16) & 0xff);
            b[off + 3] = (byte)((v >> 24) & 0xff);
        }

        private static byte[] BuildClickWav(double f1, double f2, double durSec, double decay, double vol)
        {
            int sr = 22050;
            int n = (int)Math.Round(sr * durSec);
            int dataLen = n * 2;
            byte[] wav = new byte[44 + dataLen];
            System.Text.Encoding.ASCII.GetBytes("RIFF").CopyTo(wav, 0);
            WriteInt(wav, 4, 36 + dataLen);
            System.Text.Encoding.ASCII.GetBytes("WAVE").CopyTo(wav, 8);
            System.Text.Encoding.ASCII.GetBytes("fmt ").CopyTo(wav, 12);
            WriteInt(wav, 16, 16);
            wav[20] = 1; wav[21] = 0;              // PCM
            wav[22] = 1; wav[23] = 0;              // 单声道
            WriteInt(wav, 24, sr);
            WriteInt(wav, 28, sr * 2);
            wav[32] = 2; wav[33] = 0;              // blockAlign
            wav[34] = 16; wav[35] = 0;             // 16 位
            System.Text.Encoding.ASCII.GetBytes("data").CopyTo(wav, 36);
            WriteInt(wav, 40, dataLen);

            Random rnd = new Random(20261223);
            for (int i = 0; i < n; i++)
            {
                double t = (double)i / sr;
                double env = Math.Exp(-decay * t);
                double noise = (rnd.NextDouble() * 2.0 - 1.0) * Math.Exp(-t * decay * 3.0) * 0.35;
                double s = (Math.Sin(2.0 * Math.PI * f1 * t) * 0.60
                          + Math.Sin(2.0 * Math.PI * f2 * t) * 0.25
                          + noise) * env * vol;
                if (s > 1.0) s = 1.0;
                if (s < -1.0) s = -1.0;
                short sample = (short)Math.Round(s * 32767.0);
                wav[44 + i * 2] = (byte)(sample & 0xff);
                wav[44 + i * 2 + 1] = (byte)((sample >> 8) & 0xff);
            }
            return wav;
        }
    }

    /// <summary>统一界面配色，保持蓝色主色调与浅色层次。</summary>
    internal static class UiPalette
    {
        public static readonly Color Bg = Color.FromArgb(242, 246, 251);
        public static readonly Color Surface = Color.White;
        public static readonly Color Border = Color.FromArgb(222, 232, 243);
        public static readonly Color BorderStrong = Color.FromArgb(184, 208, 234);
        public static readonly Color Primary = Color.FromArgb(0, 120, 212);
        public static readonly Color PrimaryHover = Color.FromArgb(232, 243, 255);
        public static readonly Color PrimaryPressed = Color.FromArgb(211, 231, 251);
        public static readonly Color Text = Color.FromArgb(38, 56, 76);
        public static readonly Color TextSecondary = Color.FromArgb(98, 116, 137);
        public static readonly Color TextMuted = Color.FromArgb(142, 158, 176);
        public static readonly Color RowAlt = Color.FromArgb(249, 251, 254);
        public static readonly Color HeaderBg = Color.FromArgb(237, 243, 250);
        public static readonly Color SelectionBg = Color.FromArgb(220, 236, 255);
        public static readonly Color SelectionText = Color.FromArgb(20, 56, 94);
        public static readonly Color InputBg = Color.FromArgb(243, 249, 255);
    }

    internal static class UiTheme
    {
        public static void StyleGrid(DataGridView g)
        {
            if (g == null) return;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.EnableHeadersVisualStyles = false;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            g.ColumnHeadersHeight = Math.Max(38, g.ColumnHeadersHeight);
            g.RowTemplate.Height = 34;

            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.ForeColor = UiPalette.Text;
            g.ColumnHeadersDefaultCellStyle.SelectionBackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.SelectionForeColor = UiPalette.Text;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Padding = new Padding(8, 0, 8, 0);

            g.DefaultCellStyle.BackColor = Color.White;
            g.DefaultCellStyle.ForeColor = UiPalette.Text;
            g.DefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F);
            g.DefaultCellStyle.SelectionBackColor = UiPalette.SelectionBg;
            g.DefaultCellStyle.SelectionForeColor = UiPalette.SelectionText;
            g.DefaultCellStyle.Padding = new Padding(8, 0, 8, 0);

            g.AlternatingRowsDefaultCellStyle.BackColor = UiPalette.RowAlt;
            g.AlternatingRowsDefaultCellStyle.ForeColor = UiPalette.Text;
            g.AlternatingRowsDefaultCellStyle.SelectionBackColor = UiPalette.SelectionBg;
            g.AlternatingRowsDefaultCellStyle.SelectionForeColor = UiPalette.SelectionText;

            g.CellPainting += GridCellPainting;

            foreach (DataGridViewColumn col in g.Columns)
            {
                if (col is DataGridViewCheckBoxColumn)
                {
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                    col.DefaultCellStyle.Padding = new Padding(0);
                    col.HeaderCell.Style.WrapMode = DataGridViewTriState.False;
                    if (col.Width < 58) col.Width = 58;
                    col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
                    col.HeaderCell.Style.Padding = new Padding(0);
                }
            }
        }

        private static void GridCellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            DataGridView g = sender as DataGridView;
            if (g == null) return;
            DataGridViewCheckBoxColumn cbCol = g.Columns[e.ColumnIndex] as DataGridViewCheckBoxColumn;
            if (cbCol == null) return;

            e.PaintBackground(e.ClipBounds, true);
            object v = g.Rows[e.RowIndex].Cells[e.ColumnIndex].Value;
            bool val = false;
            if (v is bool) val = (bool)v;
            else if (v != null) { try { val = Convert.ToBoolean(v); } catch { } }
            bool en = g.Enabled && !g.Rows[e.RowIndex].Cells[e.ColumnIndex].ReadOnly;

            Rectangle cell = e.CellBounds;
            int box = 16;
            int x = cell.Left + Math.Max(0, (cell.Width - box) / 2);
            int y = cell.Top + Math.Max(0, (cell.Height - box) / 2);
            Rectangle r = new Rectangle(x, y, box, box);
            Graphics gr = e.Graphics;
            SmoothingMode oldMode = gr.SmoothingMode;
            gr.SmoothingMode = SmoothingMode.AntiAlias;
            Color border = !en ? Color.FromArgb(198, 207, 218) : (val ? UiPalette.Primary : Color.FromArgb(146, 171, 197));
            Color fill = !en ? Color.FromArgb(245, 247, 250) : (val ? UiPalette.Primary : Color.White);
            using (GraphicsPath path = RoundedButton.RoundRectPath(r, 4))
            {
                using (SolidBrush b = new SolidBrush(fill)) gr.FillPath(b, path);
                using (Pen pen = new Pen(border, 1.4f)) gr.DrawPath(pen, path);
            }
            if (val)
            {
                using (Pen ck = new Pen(en ? Color.White : Color.FromArgb(190, 198, 208), 1.9f))
                {
                    ck.StartCap = LineCap.Round;
                    ck.EndCap = LineCap.Round;
                    ck.LineJoin = LineJoin.Round;
                    PointF[] pts = new PointF[] {
                        new PointF(r.Left + 3.5f, r.Top + 8.1f),
                        new PointF(r.Left + 6.7f, r.Top + 11.2f),
                        new PointF(r.Left + 12.2f, r.Top + 4.9f)
                    };
                    gr.DrawLines(ck, pts);
                }
            }
            gr.SmoothingMode = oldMode;
            e.Paint(e.ClipBounds, DataGridViewPaintParts.Border);
            e.Handled = true;
        }
        public static void ApplyTypography(Control root)
        {
            if (root == null) return;
            foreach (Control c in root.Controls)
            {
                Label lbl = c as Label;
                if (lbl != null)
                {
                    if (lbl.ForeColor == SystemColors.ControlText || lbl.ForeColor == Color.Black)
                        lbl.ForeColor = UiPalette.Text;
                    if (lbl.AutoSize && !string.IsNullOrEmpty(lbl.Text) && lbl.Text.EndsWith("："))
                    {
                        lbl.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
                        lbl.ForeColor = Color.FromArgb(43, 72, 104);
                    }
                }
                if (c.HasChildren) ApplyTypography(c);
            }
        }
    }

    /// <summary>不抢夺键盘焦点的自绘标签控件，避免选中标签出现系统焦点虚线框。</summary>
    public class ModernTabControl : TabControl
    {
        public ModernTabControl()
        {
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
        }
    }
    /// <summary>带细分隔线的白色工具栏/操作栏面板。</summary>
    public class SurfacePanel : Panel
    {
        public bool TopBorder { get; set; }
        public bool BottomBorder { get; set; }
        public Color BorderColor { get; set; }

        public SurfacePanel()
        {
            BackColor = Color.White;
            BorderColor = UiPalette.Border;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (!TopBorder && !BottomBorder) return;
            using (Pen pen = new Pen(BorderColor, 1f))
            {
                if (TopBorder) e.Graphics.DrawLine(pen, 0, 0, Width - 1, 0);
                if (BottomBorder) e.Graphics.DrawLine(pen, 0, Height - 1, Width - 1, Height - 1);
            }
        }
    }

    /// <summary>自绘圆角复选框，统一勾选颜色与悬停反馈。</summary>
    public class ModernCheckBox : CheckBox
    {
        private bool hover = false;

        public ModernCheckBox()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.Transparent;
            ForeColor = UiPalette.Text;
            Font = new Font("Microsoft YaHei UI", 9.5F);
            Cursor = Cursors.Hand;
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size ts = TextRenderer.MeasureText(Text ?? "", Font);
            return new Size(24 + ts.Width + 6, Math.Max(24, ts.Height + 4));
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnCheckedChanged(EventArgs e) { Invalidate(); base.OnCheckedChanged(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
        protected override void OnFontChanged(EventArgs e) { base.OnFontChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color parentBg = Parent != null ? Parent.BackColor : Color.White;
            if (parentBg.A == 0) parentBg = Color.White;
            using (SolidBrush bg = new SolidBrush(parentBg)) g.FillRectangle(bg, ClientRectangle);

            bool en = Enabled;
            int box = 16;
            int x = 2;
            int y = Math.Max(0, (Height - box) / 2);
            Rectangle r = new Rectangle(x, y, box, box);

            Color border = !en ? Color.FromArgb(205, 214, 224)
                : ((Checked || hover) ? UiPalette.Primary : Color.FromArgb(146, 171, 197));
            Color fill = !en ? Color.FromArgb(245, 247, 250)
                : (Checked ? UiPalette.Primary : (hover ? UiPalette.PrimaryHover : Color.White));

            using (GraphicsPath path = RoundedButton.RoundRectPath(r, 4))
            {
                using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, path);
                using (Pen pen = new Pen(border, 1.4f)) g.DrawPath(pen, path);
            }

            if (Checked)
            {
                using (Pen ck = new Pen(Color.White, 1.9f))
                {
                    ck.StartCap = LineCap.Round;
                    ck.EndCap = LineCap.Round;
                    ck.LineJoin = LineJoin.Round;
                    PointF[] pts = new PointF[] {
                        new PointF(r.Left + 3.5f, r.Top + 8.1f),
                        new PointF(r.Left + 6.7f, r.Top + 11.2f),
                        new PointF(r.Left + 12.2f, r.Top + 4.9f)
                    };
                    g.DrawLines(ck, pts);
                }
            }

            Color textColor = !en ? Color.FromArgb(162, 172, 184) : ForeColor;
            Rectangle tr = new Rectangle(24, 0, Math.Max(1, Width - 24), Height);
            TextRenderer.DrawText(g, Text, Font, tr, textColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>带蓝色圆角虚线边框的文本输入框。</summary>
    public class DashedTextBox : UserControl
    {
        private TextBox inner;
        private bool readOnly = false;
        private bool focused = false;

        public DashedTextBox()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = UiPalette.InputBg;
            Font = new Font("Microsoft YaHei UI", 9.5F);
            inner = new TextBox();
            inner.BorderStyle = BorderStyle.None;
            inner.BackColor = UiPalette.InputBg;
            inner.ForeColor = UiPalette.Text;
            inner.Font = Font;
            inner.TextChanged += delegate { OnTextChanged(EventArgs.Empty); };
            inner.Enter += delegate { focused = true; Invalidate(); };
            inner.Leave += delegate { focused = false; Invalidate(); };
            Controls.Add(inner);
            Height = 28;
            ApplyEnabledState();
        }

        public override string Text
        {
            get { return inner == null ? "" : inner.Text; }
            set { if (inner != null) inner.Text = value ?? ""; }
        }

        public bool ReadOnly
        {
            get { return readOnly; }
            set
            {
                readOnly = value;
                if (inner != null)
                {
                    inner.ReadOnly = value;
                    inner.BackColor = UiPalette.InputBg;
                    inner.ForeColor = Enabled ? UiPalette.Text : Color.FromArgb(150, 156, 166);
                }
            }
        }

        public int MaxLength
        {
            get { return inner == null ? 0 : inner.MaxLength; }
            set { if (inner != null) inner.MaxLength = value; }
        }

        public void FocusInput()
        {
            if (inner != null && inner.CanFocus) inner.Focus();
        }

        private void ApplyEnabledState()
        {
            if (inner == null) return;
            inner.Enabled = Enabled;
            inner.BackColor = UiPalette.InputBg;
            inner.ForeColor = Enabled ? UiPalette.Text : Color.FromArgb(150, 156, 166);
        }

        private void LayoutInner()
        {
            if (inner == null) return;
            int h = Math.Min(inner.PreferredHeight, Math.Max(10, Height - 4));
            inner.SetBounds(9, Math.Max(2, (Height - h) / 2), Math.Max(10, Width - 18), h);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            ApplyEnabledState();
            Invalidate();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            if (inner != null) inner.Font = Font;
            LayoutInner();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutInner();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color bg = Enabled ? UiPalette.InputBg : Color.FromArgb(244, 247, 251);
            g.Clear(bg);
            Color borderColor = !Enabled ? Color.FromArgb(164, 200, 232)
                : (focused ? UiPalette.Primary : Color.FromArgb(42, 146, 232));
            Rectangle rect = new Rectangle(1, 1, Math.Max(2, Width - 3), Math.Max(2, Height - 3));
            int radius = Math.Min(9, Math.Min(rect.Width, rect.Height) / 2);
            using (GraphicsPath path = RoundedButton.RoundRectPath(rect, radius))
            using (Pen pen = new Pen(borderColor, focused ? 1.35f : 1.0f))
            {
                pen.DashPattern = new float[] { 4f, 3f };
                pen.LineJoin = LineJoin.Round;
                g.DrawPath(pen, path);
            }
            base.OnPaint(e);
        }
    }

    public class RoundedButton : Button
    {
        private bool hover = false;
        private bool pressed = false;

        public RoundedButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            BackColor = Color.White;
            ForeColor = Color.FromArgb(38, 92, 148);
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; pressed = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { pressed = true; Invalidate(); UiSound.PlayMouse(); } base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { pressed = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Space || e.KeyCode == Keys.Enter || e.KeyCode == Keys.Return) UiSound.PlayKeyboard();
            base.OnKeyDown(e);
        }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

        internal static GraphicsPath RoundRectPath(Rectangle r, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int d = radius * 2;
            if (d <= 0)
            {
                path.AddRectangle(r);
                return path;
            }
            if (d > r.Width) d = r.Width;
            if (d > r.Height) d = r.Height;
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color parentBg = Parent != null ? Parent.BackColor : SystemColors.Control;
            g.Clear(parentBg);

            Color bg = BackColor;
            bool light = bg.GetBrightness() > 0.72f;
            bool neutralLight = light && Math.Abs(bg.R - bg.G) < 18 && Math.Abs(bg.G - bg.B) < 18;
            bool danger = bg.R > 160 && bg.G < 95 && bg.B < 95;

            Color fill = bg;
            Color textColor = ForeColor;
            Color borderColor = Color.FromArgb(184, 208, 234);

            if (!Enabled)
            {
                fill = light ? Color.FromArgb(246, 248, 251) : ControlPaint.Light(bg, 0.55f);
                textColor = light ? Color.FromArgb(154, 164, 176) : Color.FromArgb(245, 248, 251);
                borderColor = light ? Color.FromArgb(220, 229, 239) : ControlPaint.Light(bg, 0.45f);
            }
            else if (!light)
            {
                // 主操作 / 危险操作：实心圆角按钮，悬停时提亮
                if (danger) bg = Color.FromArgb(224, 68, 74);
                fill = bg;
                textColor = ForeColor;
                borderColor = ControlPaint.Light(bg, 0.16f);
                if (pressed) fill = ControlPaint.Dark(bg, 0.10f);
                else if (hover) fill = ControlPaint.Light(bg, 0.09f);
            }
            else
            {
                // 次级按钮：白底细蓝灰边框，悬停浅蓝填充
                fill = pressed ? UiPalette.PrimaryPressed : (hover ? UiPalette.PrimaryHover : (neutralLight ? Color.White : bg));
                borderColor = (hover || pressed) ? UiPalette.Primary : Color.FromArgb(184, 208, 234);
                if (ForeColor.GetBrightness() < 0.55f && ForeColor.R > 110)
                    textColor = Color.FromArgb(150, 160, 172);
            }

            Rectangle rect = new Rectangle(1, 1, Math.Max(2, Width - 3), Math.Max(2, Height - 3));
            int radius = Math.Min(8, Math.Min(rect.Width, rect.Height) / 2);
            using (GraphicsPath path = RoundRectPath(rect, radius))
            {
                using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, path);
                using (Pen pen = new Pen(borderColor, 1.0f))
                {
                    pen.LineJoin = LineJoin.Round;
                    g.DrawPath(pen, path);
                }
            }

            TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis;
            Rectangle textRect = new Rectangle(4, 2, Math.Max(1, Width - 8), Math.Max(1, Height - 4));
            TextRenderer.DrawText(g, Text, Font, textRect, textColor, flags);
        }
    }

    /// <summary>蓝色圆角虚线边框的自绘滚动条，支持箭头步进、点击滑槽翻页和拖动滑块。</summary>
    public class RoundedScrollBar : Control
    {
        private bool horizontal;
        private bool hover = false;
        private bool dragging = false;
        private int dragOffset = 0;

        private int minVal = 0;
        private int maxVal = 0;
        private int rawValue = 0;
        private int largeVal = 1;
        private int smallVal = 1;

        private const int ArrowSize = 12;

        public event EventHandler Scroll;

        public RoundedScrollBar(bool isHorizontal)
        {
            horizontal = isHorizontal;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            TabStop = false;
        }

        public bool Horizontal { get { return horizontal; } }

        public int Minimum
        {
            get { return minVal; }
            set { minVal = value; ClampValue(); Invalidate(); }
        }

        public int Maximum
        {
            get { return maxVal; }
            set { maxVal = value; ClampValue(); Invalidate(); }
        }

        public int Value
        {
            get { return rawValue; }
            set { rawValue = value; ClampValue(); Invalidate(); }
        }

        public int LargeChange
        {
            get { return largeVal; }
            set { largeVal = Math.Max(1, value); ClampValue(); Invalidate(); }
        }

        public int SmallChange
        {
            get { return smallVal; }
            set { smallVal = Math.Max(1, value); }
        }

        private int EffectiveMax()
        {
            return Math.Max(minVal, maxVal - largeVal + 1);
        }

        private void ClampValue()
        {
            int hi = EffectiveMax();
            if (rawValue < minVal) rawValue = minVal;
            if (rawValue > hi) rawValue = hi;
        }

        private Rectangle FullRect()
        {
            return new Rectangle(1, 1, Math.Max(2, Width - 3), Math.Max(2, Height - 3));
        }

        private Rectangle TrackRect()
        {
            if (horizontal)
                return new Rectangle(ArrowSize, 4, Math.Max(4, Width - ArrowSize * 2), Math.Max(4, Height - 8));
            return new Rectangle(4, ArrowSize, Math.Max(4, Width - 8), Math.Max(4, Height - ArrowSize * 2));
        }

        private Rectangle ThumbRect()
        {
            Rectangle t = TrackRect();
            int span = horizontal ? t.Width : t.Height;
            int total = Math.Max(1, maxVal - minVal + 1);
            float ratio = (float)largeVal / (float)total;
            if (ratio < 0.12f) ratio = 0.12f;
            if (ratio > 1f) ratio = 1f;
            int thumbLen = (int)Math.Round(span * ratio);
            thumbLen = Math.Max(18, Math.Min(span, thumbLen));
            int hi = EffectiveMax();
            int range = hi - minVal;
            float frac = range > 0 ? (float)(rawValue - minVal) / (float)range : 0f;
            if (frac < 0f) frac = 0f;
            if (frac > 1f) frac = 1f;
            int avail = Math.Max(0, span - thumbLen);
            int pos = (int)Math.Round(avail * frac);
            if (horizontal)
                return new Rectangle(t.Left + pos, t.Top, thumbLen, t.Height);
            return new Rectangle(t.Left, t.Top + pos, t.Width, thumbLen);
        }

        private bool HitArrow(Point p, bool first)
        {
            if (horizontal)
            {
                if (first) return p.X >= 0 && p.X < ArrowSize;
                return p.X <= Width && p.X > Width - ArrowSize;
            }
            else
            {
                if (first) return p.Y >= 0 && p.Y < ArrowSize;
                return p.Y <= Height && p.Y > Height - ArrowSize;
            }
        }

        private void RaiseScroll()
        {
            EventHandler h = Scroll;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void SetFromUser(int newValue)
        {
            int hi = EffectiveMax();
            if (newValue < minVal) newValue = minVal;
            if (newValue > hi) newValue = hi;
            if (newValue != rawValue)
            {
                rawValue = newValue;
                Invalidate();
                RaiseScroll();
            }
        }

        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled || e.Button != MouseButtons.Left) return;
            Point p = e.Location;
            if (HitArrow(p, true)) { SetFromUser(rawValue - smallVal); return; }
            if (HitArrow(p, false)) { SetFromUser(rawValue + smallVal); return; }
            Rectangle thumb = ThumbRect();
            if (thumb.Contains(p))
            {
                dragging = true;
                dragOffset = horizontal ? p.X - thumb.Left : p.Y - thumb.Top;
                Capture = true;
                Invalidate();
            }
            else
            {
                bool before = horizontal ? p.X < thumb.Left : p.Y < thumb.Top;
                SetFromUser(rawValue + (before ? -largeVal : largeVal));
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!dragging || !Enabled) return;
            Rectangle t = TrackRect();
            Rectangle thumb = ThumbRect();
            int span = horizontal ? t.Width : t.Height;
            int thumbLen = horizontal ? thumb.Width : thumb.Height;
            int avail = Math.Max(0, span - thumbLen);
            int pos = (horizontal ? e.X - t.Left - dragOffset : e.Y - t.Top - dragOffset);
            if (pos < 0) pos = 0;
            if (pos > avail) pos = avail;
            int hi = EffectiveMax();
            int range = hi - minVal;
            float frac = avail > 0 ? (float)pos / (float)avail : 0f;
            int nv = minVal + (int)Math.Round(frac * range);
            if (nv != rawValue)
            {
                rawValue = nv;
                ClampValue();
                Invalidate();
                RaiseScroll();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (dragging)
            {
                dragging = false;
                Capture = false;
                Invalidate();
            }
        }

        private void DrawTriangle(Graphics g, Point center, int dirX, int dirY, Color color)
        {
            PointF[] pts;
            int s = 4;
            if (dirY != 0)
            {
                pts = new PointF[] {
                    new PointF(center.X - s, center.Y - dirY * s / 2),
                    new PointF(center.X + s, center.Y - dirY * s / 2),
                    new PointF(center.X, center.Y + dirY * s)
                };
            }
            else
            {
                pts = new PointF[] {
                    new PointF(center.X - dirX * s / 2, center.Y - s),
                    new PointF(center.X - dirX * s / 2, center.Y + s),
                    new PointF(center.X + dirX * s, center.Y)
                };
            }
            using (SolidBrush b = new SolidBrush(color)) g.FillPolygon(b, pts);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color parentBg = Parent != null ? Parent.BackColor : SystemColors.Control;
            g.Clear(parentBg);

            bool en = Enabled;
            Color borderColor = en ? Color.FromArgb(30, 136, 229) : Color.FromArgb(164, 200, 232);
            Color fillColor = en ? Color.FromArgb(243, 249, 255) : UiPalette.Bg;

            Rectangle full = FullRect();
            int radius = Math.Min(10, Math.Min(full.Width, full.Height) / 2);
            using (GraphicsPath path = RoundedButton.RoundRectPath(full, radius))
            {
                using (SolidBrush b = new SolidBrush(fillColor)) g.FillPath(b, path);
                using (Pen pen = new Pen(borderColor, 1.0f))
                {
                    pen.DashPattern = new float[] { 4f, 3f };
                    pen.LineJoin = LineJoin.Round;
                    g.DrawPath(pen, path);
                }
            }

            Color arrowColor = en ? Color.FromArgb(30, 136, 229) : Color.FromArgb(170, 202, 232);
            if (horizontal)
            {
                DrawTriangle(g, new Point(ArrowSize / 2 + 2, Height / 2), -1, 0, arrowColor);
                DrawTriangle(g, new Point(Width - ArrowSize / 2 - 2, Height / 2), 1, 0, arrowColor);
            }
            else
            {
                DrawTriangle(g, new Point(Width / 2, ArrowSize / 2 + 1), 0, -1, arrowColor);
                DrawTriangle(g, new Point(Width / 2, Height - ArrowSize / 2 - 1), 0, 1, arrowColor);
            }

            Rectangle thumb = ThumbRect();
            Color thumbColor;
            if (!en) thumbColor = Color.FromArgb(188, 212, 236);
            else if (dragging) thumbColor = Color.FromArgb(21, 101, 192);
            else if (hover) thumbColor = Color.FromArgb(66, 165, 245);
            else thumbColor = Color.FromArgb(30, 136, 229);
            int tr = Math.Min(8, Math.Min(thumb.Width, thumb.Height) / 2);
            using (GraphicsPath tp = RoundedButton.RoundRectPath(thumb, tr))
            using (SolidBrush tb = new SolidBrush(thumbColor))
            {
                g.FillPath(tb, tp);
            }
        }
    }

    /// <summary>自定义文件夹选择对话框：带加宽的竖向/横向滚动条，方便鼠标拖动操作。</summary>
    public class FolderPickerForm : Form
    {
        private class DriveItem
        {
            public string Path;
            public string Text;
            public override string ToString() { return Text; }
        }

        private const int VBarWidth = 26;
        private const int HBarHeight = 22;

        private string currentPath = "";
        private string selectedPath = "";
        private bool syncing = false;
        private bool suppressDrive = false;

        private ComboBox cboDrives;
        private TextBox txtPath;
        private Button btnUp;
        private Button btnOk;
        private Button btnCancel;
        private Panel gridHost;
        private DataGridView grid;
        private RoundedScrollBar vb;
        private RoundedScrollBar hb;
        private Image folderIcon;

        public string SelectedPath { get { return selectedPath; } }

        private static Image CreateFolderIcon()
        {
            Bitmap bmp = new Bitmap(16, 16, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                using (SolidBrush back = new SolidBrush(Color.FromArgb(226, 168, 40)))
                {
                    g.FillPolygon(back, new Point[] {
                        new Point(1, 3), new Point(5, 3), new Point(6, 4),
                        new Point(14, 4), new Point(14, 12), new Point(1, 12)
                    });
                }
                using (SolidBrush front = new SolidBrush(Color.FromArgb(255, 207, 76)))
                {
                    g.FillPolygon(front, new Point[] {
                        new Point(2, 6), new Point(15, 6), new Point(13, 13), new Point(1, 13)
                    });
                }
                using (Pen outline = new Pen(Color.FromArgb(198, 140, 22), 1f))
                {
                    g.DrawPolygon(outline, new Point[] {
                        new Point(1, 3), new Point(5, 3), new Point(6, 4),
                        new Point(14, 4), new Point(14, 12), new Point(1, 12)
                    });
                }
                using (Pen frontLine = new Pen(Color.FromArgb(255, 236, 170), 1f))
                {
                    g.DrawLine(frontLine, 3, 7, 13, 7);
                }
            }
            return bmp;
        }

        public FolderPickerForm(string startPath)
        {
            Text = "选择文件夹";
            Font = new Font("Microsoft YaHei UI", 9.5F);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(640, 480);
            MinimumSize = new Size(520, 380);
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;
            BackColor = UiPalette.Bg;

            Label lblDrive = new Label();
            lblDrive.Text = "驱动器：";
            lblDrive.AutoSize = true;
            lblDrive.Location = new Point(12, 14);
            Controls.Add(lblDrive);

            cboDrives = new ComboBox();
            cboDrives.DropDownStyle = ComboBoxStyle.DropDownList;
            cboDrives.Location = new Point(76, 9);
            cboDrives.Width = 220;
            cboDrives.SelectedIndexChanged += cboDrives_SelectedIndexChanged;
            Controls.Add(cboDrives);

            btnUp = new RoundedButton();
            btnUp.Text = "上一级";
            btnUp.Size = new Size(90, 28);
            btnUp.Click += delegate { GoUp(); };
            Controls.Add(btnUp);

            Label lblCur = new Label();
            lblCur.Text = "当前文件夹：";
            lblCur.AutoSize = true;
            lblCur.Location = new Point(12, 49);
            Controls.Add(lblCur);

            txtPath = new TextBox();
            txtPath.ReadOnly = true;
            txtPath.BackColor = Color.White;
            Controls.Add(txtPath);

            gridHost = new Panel();
            gridHost.BackColor = Color.White;
            gridHost.BorderStyle = BorderStyle.FixedSingle;

            grid = new DataGridView();
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.ReadOnly = true;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
            grid.RowHeadersVisible = false;
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.None;
            grid.GridColor = Color.FromArgb(233, 239, 247);
            grid.AutoGenerateColumns = false;
            grid.ColumnHeadersHeight = 32;
            grid.RowTemplate.Height = 30;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            grid.ScrollBars = ScrollBars.None;

            folderIcon = CreateFolderIcon();

            DataGridViewImageColumn iconCol = new DataGridViewImageColumn();
            iconCol.HeaderText = "";
            iconCol.Width = 30;
            iconCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            iconCol.ImageLayout = DataGridViewImageCellLayout.Normal;
            iconCol.Name = "colFolderIcon";
            iconCol.ReadOnly = true;

            DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
            col.HeaderText = "文件夹名称";
            col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            col.MinimumWidth = 200;
            col.Name = "colFolder";
            col.ReadOnly = true;
            grid.Columns.Add(iconCol);
            grid.Columns.Add(col);
            UiTheme.StyleGrid(grid);

            grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0) EnterSelected();
            };
            grid.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    EnterSelected();
                }
            };
            grid.Scroll += delegate { SyncScroll(); };
            grid.Resize += delegate { SyncScroll(); };

            vb = new RoundedScrollBar(false);
            vb.Dock = DockStyle.Right;
            vb.Width = VBarWidth;
            vb.TabStop = false;
            vb.Scroll += delegate
            {
                if (syncing) return;
                syncing = true;
                try
                {
                    if (grid.RowCount > 0)
                    {
                        int idx = Math.Min(vb.Value, grid.RowCount - 1);
                        grid.FirstDisplayedScrollingRowIndex = idx;
                    }
                }
                catch { }
                finally { syncing = false; }
            };

            hb = new RoundedScrollBar(true);
            hb.Dock = DockStyle.Bottom;
            hb.Height = HBarHeight;
            hb.TabStop = false;
            hb.Scroll += delegate
            {
                if (syncing) return;
                syncing = true;
                try { grid.HorizontalScrollingOffset = Math.Max(0, hb.Value); }
                catch { }
                finally { syncing = false; }
            };

            grid.Dock = DockStyle.Fill;
            gridHost.Controls.Add(grid);
            gridHost.Controls.Add(vb);
            gridHost.Controls.Add(hb);
            Controls.Add(gridHost);

            btnOk = new RoundedButton();
            btnOk.Text = "确定";
            btnOk.Size = new Size(100, 34);
            btnOk.Click += delegate { AcceptCurrent(); };
            Controls.Add(btnOk);

            btnCancel = new RoundedButton();
            btnCancel.Text = "取消";
            btnCancel.Size = new Size(100, 34);
            btnCancel.DialogResult = DialogResult.Cancel;
            Controls.Add(btnCancel);

            AcceptButton = btnOk;
            CancelButton = btnCancel;

            LoadDrives();
            LayoutChildren();

            string init = startPath;
            if (string.IsNullOrEmpty(init) || !Directory.Exists(init))
            {
                init = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }
            if (string.IsNullOrEmpty(init) || !Directory.Exists(init))
            {
                init = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            }
            LoadFolder(init);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutChildren();
        }

        private void LayoutChildren()
        {
            if (cboDrives == null) return;
            int w = ClientSize.Width;
            int h = ClientSize.Height;
            btnUp.Location = new Point(w - 12 - btnUp.Width, 8);
            txtPath.Location = new Point(104, 45);
            txtPath.Size = new Size(Math.Max(120, w - 104 - 12), 26);
            gridHost.Location = new Point(12, 80);
            gridHost.Size = new Size(Math.Max(200, w - 24), Math.Max(120, h - 80 - 58));
            btnCancel.Location = new Point(w - 12 - btnCancel.Width, h - 12 - btnCancel.Height);
            btnOk.Location = new Point(btnCancel.Left - 10 - btnOk.Width, btnCancel.Top);
        }

        private void LoadDrives()
        {
            cboDrives.Items.Clear();
            try
            {
                foreach (DriveInfo d in DriveInfo.GetDrives())
                {
                    try
                    {
                        if (!d.IsReady) continue;
                        string label = d.VolumeLabel;
                        DriveItem it = new DriveItem();
                        it.Path = d.RootDirectory.FullName;
                        it.Text = d.Name + (string.IsNullOrEmpty(label) ? "" : "  (" + label + ")");
                        cboDrives.Items.Add(it);
                    }
                    catch { }
                }
            }
            catch { }
        }

        private void cboDrives_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (suppressDrive) return;
            DriveItem it = cboDrives.SelectedItem as DriveItem;
            if (it != null) LoadFolder(it.Path);
        }

        private void SyncDriveSelection()
        {
            suppressDrive = true;
            try
            {
                string root = Path.GetPathRoot(currentPath);
                for (int i = 0; i < cboDrives.Items.Count; i++)
                {
                    DriveItem it = cboDrives.Items[i] as DriveItem;
                    if (it != null && root != null && string.Equals(it.Path, root, StringComparison.OrdinalIgnoreCase))
                    {
                        cboDrives.SelectedIndex = i;
                        break;
                    }
                }
            }
            catch { }
            finally { suppressDrive = false; }
        }

        private void LoadFolder(string path)
        {
            string full = "";
            try { full = Path.GetFullPath(path); }
            catch { full = ""; }
            if (full.Length == 0 || !Directory.Exists(full))
            {
                full = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }
            if (string.IsNullOrEmpty(full) || !Directory.Exists(full))
            {
                full = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            }
            try
            {
                string root = Path.GetPathRoot(full);
                if (root != null && full.Length > root.Length) full = full.TrimEnd('\\');
            }
            catch { }

            currentPath = full;
            txtPath.Text = currentPath;
            DirectoryInfo parent = null;
            try { parent = Directory.GetParent(currentPath); } catch { }
            btnUp.Enabled = parent != null;
            SyncDriveSelection();

            grid.Rows.Clear();
            List<string> dirs = new List<string>();
            try
            {
                foreach (string d in Directory.GetDirectories(currentPath)) dirs.Add(d);
            }
            catch { }
            dirs.Sort(delegate(string a, string b)
            {
                return string.Compare(Path.GetFileName(a), Path.GetFileName(b), StringComparison.CurrentCultureIgnoreCase);
            });
            grid.SuspendLayout();
            foreach (string d in dirs)
            {
                int i = grid.Rows.Add(folderIcon, Path.GetFileName(d));
                grid.Rows[i].Tag = d;
            }
            grid.ResumeLayout();
            grid.ClearSelection();
            SyncScroll();
        }

        private void GoUp()
        {
            try
            {
                DirectoryInfo p = Directory.GetParent(currentPath);
                if (p != null) LoadFolder(p.FullName);
            }
            catch { }
        }

        private void EnterSelected()
        {
            if (grid.SelectedRows.Count == 0) return;
            string dir = grid.SelectedRows[0].Tag as string;
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) LoadFolder(dir);
        }

        private void AcceptCurrent()
        {
            string chosen = currentPath;
            if (grid.SelectedRows.Count > 0)
            {
                string dir = grid.SelectedRows[0].Tag as string;
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) chosen = dir;
            }
            selectedPath = chosen;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void SyncScroll()
        {
            if (syncing) return;
            syncing = true;
            try
            {
                int rc = grid.RowCount;
                int visible = 1;
                try { visible = Math.Max(1, grid.DisplayedRowCount(false)); } catch { }
                vb.Minimum = 0;
                vb.Maximum = Math.Max(0, rc - 1);
                vb.LargeChange = Math.Max(1, Math.Min(visible, Math.Max(1, rc)));
                vb.SmallChange = 1;
                vb.Enabled = rc > visible;

                int first = 0;
                try { first = grid.FirstDisplayedScrollingRowIndex; } catch { }
                if (first < 0) first = 0;
                int maxFirst = Math.Max(0, rc - visible);
                vb.Value = Math.Min(first, maxFirst);

                long totalW = 0;
                foreach (DataGridViewColumn c in grid.Columns)
                {
                    if (c.Visible) totalW += c.Width;
                }
                int clientW = Math.Max(1, grid.ClientSize.Width);
                long maxOffL = Math.Max(0, totalW - clientW);
                int maxOff = (int)Math.Min(int.MaxValue / 2, maxOffL);
                hb.Minimum = 0;
                hb.Maximum = Math.Max(0, (int)Math.Min(int.MaxValue / 2, totalW - 1));
                hb.LargeChange = Math.Max(1, clientW);
                hb.SmallChange = 30;
                hb.Enabled = maxOff > 0;
                int off = 0;
                try { off = grid.HorizontalScrollingOffset; } catch { }
                hb.Value = Math.Max(0, Math.Min(off, maxOff));
            }
            catch { }
            finally { syncing = false; }
        }
    }

    /// <summary>批量重命名图片中的单张图片项。</summary>
    public class ImageRenameItem
    {
        public string Folder;
        public string FolderPart;
        public string OldPath;
        public string OldName;
        public DateTime TakenDate;
        public bool DateFromExif;
        public string DateKey;
        public string NewName;
        public string TargetPath;
        public string Note;
        public bool CanRename;
    }

    /// <summary>图片重命名的多选组成项。</summary>
    public class ImageRenameOptions
    {
        public bool UsePrefix = false;
        public string Prefix = "";
        public bool UseSuffix = false;
        public string Suffix = "";
        public bool UseDate = true;
        public bool UseFolderName = false;
        public bool UseNumber = true;

        public bool AnySelected
        {
            get { return UsePrefix || UseSuffix || UseDate || UseFolderName || UseNumber; }
        }
    }

    public class ImageBatchPlan
    {
        public string Root;
        public bool IncludeSub;
        public bool UsePrefix = false;
        public string Prefix = "";
        public bool UseSuffix = false;
        public string Suffix = "";
        public bool UseDate = true;
        public bool UseFolderName = false;
        public bool UseNumber = true;
        public List<ImageRenameItem> Items = new List<ImageRenameItem>();
        public List<string> Warnings = new List<string>();
        public int TotalImages;
        public int RenamableCount;
        public int SkippedCount;

        public string GetPatternText()
        {
            List<string> parts = new List<string>();
            if (UsePrefix) parts.Add("前缀" + (string.IsNullOrEmpty(Prefix) ? "" : "（" + Prefix + "）"));
            if (UseDate) parts.Add("日期");
            if (UseFolderName) parts.Add("文件夹");
            if (UseSuffix) parts.Add("后缀" + (string.IsNullOrEmpty(Suffix) ? "" : "（" + Suffix + "）"));
            if (UseNumber) parts.Add("数字");
            if (parts.Count == 0) return "未选择";
            return string.Join(" + ", parts.ToArray());
        }

        public string GetPatternShortText()
        {
            List<string> parts = new List<string>();
            if (UsePrefix) parts.Add("前缀");
            if (UseDate) parts.Add("日期");
            if (UseFolderName) parts.Add("文件夹名");
            if (UseSuffix) parts.Add("后缀");
            if (UseNumber) parts.Add("数字");
            if (parts.Count == 0) return "未选择";
            return string.Join("_", parts.ToArray());
        }
    }

    /// <summary>按所选组成项（日期 / 所在文件夹名 / 数字编号）把图片重命名为“组合_part_序号.扩展名”。</summary>
    public static class ImageBatchRenamer
    {
        private static readonly HashSet<string> ImageExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".jpg", ".jpeg", ".jfif", ".png", ".bmp", ".gif",
            ".tif", ".tiff", ".webp", ".heic", ".heif"
        };

        public static bool IsSupportedImage(string path)
        {
            return ImageExts.Contains(Path.GetExtension(path));
        }

        private static void EnsureDir(string dir, bool includeSub, List<string> files, List<string> warnings, CancellationToken ct)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(dir);
            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                string cur = stack.Pop();
                string[] fs = null;
                try { fs = Directory.GetFiles(cur); }
                catch (Exception ex)
                {
                    if (warnings.Count < 20) warnings.Add("无法访问文件夹：" + cur + "（" + ex.Message + "）");
                }
                if (fs != null)
                {
                    foreach (string f in fs)
                    {
                        ct.ThrowIfCancellationRequested();
                        string name = Path.GetFileName(f);
                        if (name.StartsWith("~$") || name.StartsWith("~ruing_")) continue;
                        if (!IsSupportedImage(f)) continue;
                        FileAttributes attr;
                        try { attr = File.GetAttributes(f); }
                        catch { continue; }
                        if ((attr & FileAttributes.System) != 0 || (attr & FileAttributes.Hidden) != 0) continue;
                        files.Add(f);
                    }
                }
                if (!includeSub) continue;
                string[] dirs = null;
                try { dirs = Directory.GetDirectories(cur); }
                catch { dirs = null; }
                if (dirs == null) continue;
                foreach (string d in dirs)
                {
                    try
                    {
                        FileAttributes da = File.GetAttributes(d);
                        if ((da & FileAttributes.ReparsePoint) != 0) continue;
                        if ((da & FileAttributes.System) != 0) continue;
                        stack.Push(d);
                    }
                    catch { }
                }
            }
        }

        private static bool TryParseExifDate(byte[] bytes, out DateTime dt)
        {
            dt = DateTime.MinValue;
            if (bytes == null || bytes.Length < 10) return false;
            string s = Encoding.ASCII.GetString(bytes).Trim('\0', ' ', '\r', '\n');
            string[] formats = new string[]
            {
                "yyyy:MM:dd HH:mm:ss",
                "yyyy:MM:dd HH:mm",
                "yyyy:MM:dd",
                "yyyy-MM-dd HH:mm:ss",
                "yyyy-MM-dd"
            };
            if (!DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) return false;
            if (dt.Year < 1900 || dt.Year > 2200) return false;
            return true;
        }

        /// <summary>读取 EXIF 拍摄日期：优先 DateTimeOriginal，其次 DateTimeDigitized，最后 DateTime。</summary>
        private static bool TryReadExifDate(string path, out DateTime dt)
        {
            dt = DateTime.MinValue;
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (Image img = Image.FromStream(fs, false, false))
                {
                    Dictionary<int, byte[]> props = new Dictionary<int, byte[]>();
                    foreach (PropertyItem pi in img.PropertyItems)
                    {
                        if (pi == null || pi.Value == null) continue;
                        if (pi.Id == 0x9003 || pi.Id == 0x9004 || pi.Id == 0x0132) props[pi.Id] = pi.Value;
                    }
                    int[] order = new int[] { 0x9003, 0x9004, 0x0132 };
                    foreach (int id in order)
                    {
                        byte[] val;
                        if (props.TryGetValue(id, out val) && TryParseExifDate(val, out dt)) return true;
                    }
                }
            }
            catch { }
            dt = DateTime.MinValue;
            return false;
        }

        private static string GetFolderPart(string folder)
        {
            string raw = "";
            try
            {
                raw = Path.GetFileName(folder.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
                if (string.IsNullOrEmpty(raw))
                {
                    string root = Path.GetPathRoot(folder);
                    if (!string.IsNullOrEmpty(root))
                        raw = root.TrimEnd('\\', '/').Replace(":", "");
                }
            }
            catch { }
            string s = DocumentBatchRenamer.SanitizeTitle(raw);
            return s.Length == 0 ? "根目录" : s;
        }

        private static string BuildBaseName(ImageRenameItem it, ImageRenameOptions opt)
        {
            List<string> parts = new List<string>();
            if (opt.UsePrefix)
            {
                string prefix = DocumentBatchRenamer.SanitizeTitle(opt.Prefix);
                if (prefix.Length > 0) parts.Add(prefix);
            }
            if (opt.UseDate) parts.Add(it.DateKey);
            if (opt.UseFolderName) parts.Add(it.FolderPart);
            if (opt.UseSuffix)
            {
                string suffix = DocumentBatchRenamer.SanitizeTitle(opt.Suffix);
                if (suffix.Length > 0) parts.Add(suffix);
            }
            return string.Join("_", parts.ToArray());
        }

        private static string BuildItemNote(ImageRenameOptions opt, bool fromExif)
        {
            List<string> parts = new List<string>();
            if (opt.UsePrefix) parts.Add("前缀");
            if (opt.UseDate) parts.Add(fromExif ? "EXIF 日期" : "文件修改日期");
            if (opt.UseFolderName) parts.Add("文件夹");
            if (opt.UseSuffix) parts.Add("后缀");
            if (opt.UseNumber) parts.Add("数字");
            return string.Join(" + ", parts.ToArray());
        }

        public static ImageBatchPlan BuildPlan(string root, bool includeSub, ImageRenameOptions options, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            if (options == null) options = new ImageRenameOptions();
            ImageBatchPlan plan = new ImageBatchPlan();
            plan.Root = root;
            plan.IncludeSub = includeSub;
            plan.UsePrefix = options.UsePrefix;
            plan.Prefix = (options.Prefix ?? "").Trim();
            plan.UseSuffix = options.UseSuffix;
            plan.Suffix = (options.Suffix ?? "").Trim();
            plan.UseDate = options.UseDate;
            plan.UseFolderName = options.UseFolderName;
            plan.UseNumber = options.UseNumber;
            if (status != null) status.Report("正在查找图片…");
            List<string> files = new List<string>();
            EnsureDir(root, includeSub, files, plan.Warnings, ct);
            files.Sort(StringComparer.OrdinalIgnoreCase);
            plan.TotalImages = files.Count;
            if (files.Count == 0)
            {
                if (progress != null) progress.Report(100);
                if (status != null) status.Report("未找到支持的图片文件。");
                return plan;
            }

            for (int i = 0; i < files.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                string path = files[i];
                string name = Path.GetFileName(path);
                if (status != null)
                    status.Report(string.Format("正在读取图片信息（{0}/{1}）：{2}", i + 1, files.Count, name));

                ImageRenameItem item = new ImageRenameItem();
                item.OldPath = path;
                item.OldName = name;
                item.Folder = Path.GetDirectoryName(path);
                item.FolderPart = GetFolderPart(item.Folder);

                DateTime dt;
                bool fromExif = TryReadExifDate(path, out dt);
                if (!fromExif)
                {
                    try { dt = File.GetLastWriteTime(path); }
                    catch { dt = DateTime.MinValue; }
                }
                if (dt == DateTime.MinValue || dt.Year < 1900 || dt.Year > 2200)
                {
                    item.CanRename = false;
                    item.Note = "跳过：无法读取图片日期";
                    plan.Items.Add(item);
                    if (progress != null) progress.Report((int)((i + 1) * 85L / files.Count));
                    continue;
                }

                item.TakenDate = dt;
                item.DateFromExif = fromExif;
                item.DateKey = dt.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
                item.CanRename = true;
                item.Note = BuildItemNote(options, fromExif);
                plan.Items.Add(item);
                if (progress != null) progress.Report((int)((i + 1) * 85L / files.Count));
            }

            // 每个文件夹内根据所选组成项生成目标文件名；勾选“数字编号”时自动按序号去重
            IEnumerable<IGrouping<string, ImageRenameItem>> folderGroups = plan.Items
                .GroupBy(delegate(ImageRenameItem x) { return x.Folder; }, StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, ImageRenameItem> fg in folderGroups)
            {
                ct.ThrowIfCancellationRequested();
                string folder = fg.Key;
                List<ImageRenameItem> cands = fg.Where(delegate(ImageRenameItem x) { return x.CanRename; }).ToList();
                if (cands.Count == 0) continue;

                HashSet<string> reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                try
                {
                    foreach (string entry in Directory.GetFileSystemEntries(folder))
                        reserved.Add(Path.GetFileName(entry));
                }
                catch { }
                // 同批可重命名的旧文件名会先被移走，其他保留文件（含被跳过的图片）仍占用名称
                foreach (ImageRenameItem it in cands) reserved.Remove(it.OldName);

                if (options.UseNumber)
                {
                    foreach (IGrouping<string, ImageRenameItem> pg in cands.GroupBy(delegate(ImageRenameItem x) { return BuildBaseName(x, options); })
                                                                         .OrderBy(delegate(IGrouping<string, ImageRenameItem> g) { return g.Key; }, StringComparer.OrdinalIgnoreCase))
                    {
                        string prefix = pg.Key;
                        List<ImageRenameItem> ordered = pg.OrderBy(delegate(ImageRenameItem x) { return x.TakenDate; })
                                                           .ThenBy(delegate(ImageRenameItem x) { return x.OldName; }, StringComparer.OrdinalIgnoreCase)
                                                           .ToList();
                        int seq = 1;
                        foreach (ImageRenameItem it in ordered)
                        {
                            ct.ThrowIfCancellationRequested();
                            string ext = Path.GetExtension(it.OldName);
                            string candidate = "";
                            while (true)
                            {
                                string num = DocumentBatchRenamer.FormatSequenceNumber(seq);
                                candidate = (prefix.Length > 0 ? prefix + num : num) + ext;
                                seq++;
                                if (!reserved.Contains(candidate)) break;
                                if (seq > 999999) break;
                            }
                            it.NewName = candidate;
                            it.TargetPath = Path.Combine(folder, candidate);
                            reserved.Add(candidate);
                            if (string.Equals(candidate, it.OldName, StringComparison.Ordinal))
                            {
                                it.CanRename = false;
                                it.Note = "跳过：文件名已是目标格式";
                            }
                        }
                    }
                }
                else
                {
                    // 未勾选“数字编号”：直接使用所选组成项；若目标文件名已存在或同批重复则跳过
                    List<ImageRenameItem> ordered = cands.OrderBy(delegate(ImageRenameItem x) { return x.TakenDate; })
                                                          .ThenBy(delegate(ImageRenameItem x) { return x.OldName; }, StringComparer.OrdinalIgnoreCase)
                                                          .ToList();
                    foreach (ImageRenameItem it in ordered)
                    {
                        ct.ThrowIfCancellationRequested();
                        string ext = Path.GetExtension(it.OldName);
                        string prefix = BuildBaseName(it, options);
                        if (prefix.Length == 0)
                        {
                            it.CanRename = false;
                            it.Note = "跳过：未选择重命名组成项";
                            continue;
                        }
                        string candidate = prefix + ext;
                        it.NewName = candidate;
                        it.TargetPath = Path.Combine(folder, candidate);
                        if (reserved.Contains(candidate))
                        {
                            it.CanRename = false;
                            it.Note = "跳过：目标文件名重复（可勾选“数字”去重）";
                            continue;
                        }
                        reserved.Add(candidate);
                        if (string.Equals(candidate, it.OldName, StringComparison.Ordinal))
                        {
                            it.CanRename = false;
                            it.Note = "跳过：文件名已是目标格式";
                        }
                    }
                }
            }

            plan.RenamableCount = plan.Items.Count(delegate(ImageRenameItem x) { return x.CanRename; });
            plan.SkippedCount = plan.TotalImages - plan.RenamableCount;
            if (progress != null) progress.Report(100);
            if (status != null) status.Report(string.Format("图片日期识别完成：共 {0} 张图片，可重命名 {1} 张。", plan.TotalImages, plan.RenamableCount));
            return plan;
        }

        /// <summary>两阶段重命名：先全部改为同目录临时名，再改为目标名；失败时尽力回滚。</summary>
        public static BatchRenameResult Execute(List<ImageRenameItem> items)
        {
            BatchRenameResult result = new BatchRenameResult();
            List<ImageRenameItem> work = new List<ImageRenameItem>();
            foreach (ImageRenameItem it in items)
            {
                if (it == null || !it.CanRename) continue;
                if (!File.Exists(it.OldPath)) continue;
                work.Add(it);
            }
            if (work.Count == 0) { result.Success = true; return result; }

            Dictionary<string, string> temps = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (ImageRenameItem it in work)
                {
                    string tmp = Path.Combine(it.Folder, "~ruing_img_" + Guid.NewGuid().ToString("N") + ".tmp");
                    File.Move(it.OldPath, tmp);
                    temps[it.OldPath] = tmp;
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                foreach (KeyValuePair<string, string> kv in temps)
                {
                    try { if (File.Exists(kv.Value)) File.Move(kv.Value, kv.Key); }
                    catch { ok = false; }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            List<ImageRenameItem> done = new List<ImageRenameItem>();
            try
            {
                foreach (ImageRenameItem it in work)
                {
                    string tmp = temps[it.OldPath];
                    File.Move(tmp, it.TargetPath);
                    done.Add(it);
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                for (int i = done.Count - 1; i >= 0; i--)
                {
                    ImageRenameItem d = done[i];
                    try { File.Move(d.TargetPath, temps[d.OldPath]); }
                    catch { ok = false; }
                }
                for (int i = work.Count - 1; i >= 0; i--)
                {
                    ImageRenameItem w = work[i];
                    string tmp;
                    if (temps.TryGetValue(w.OldPath, out tmp))
                    {
                        try { if (File.Exists(tmp)) File.Move(tmp, w.OldPath); }
                        catch { ok = false; }
                    }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            result.Success = true;
            foreach (ImageRenameItem it in work)
                result.Renamed.Add(new KeyValuePair<string, string>(it.OldPath, it.TargetPath));
            return result;
        }
    }

    /// <summary>批量重命名音频中的单个音频项。</summary>
    public class AudioRenameItem
    {
        public string Folder;
        public string FolderPart;
        public string OldPath;
        public string OldName;
        public DateTime TakenDate;
        public string DateKey;
        public string Album = "";
        public string SongTitle = "";
        public string Artist = "";
        public string AiBaseName = "";
        public bool AiMatched;
        public bool AlreadyCanonical;
        public string NewName;
        public string TargetPath;
        public string Note;
        public bool CanRename;
    }

    /// <summary>豆包 AI 音频文件名识别结果：专辑（可省略）、歌曲名、歌手名。</summary>
    public class AudioNameAnalysis
    {
        public string Album = "";
        public string SongTitle = "";
        public string Artist = "";
        public bool AlreadyCanonical;
        public bool UsedLabels;

        public bool IsComplete
        {
            get { return SongTitle.Length > 0 && Artist.Length > 0; }
        }

        public string GetBaseName()
        {
            List<string> parts = new List<string>();
            if (!string.IsNullOrEmpty(Album)) parts.Add(Album);
            if (!string.IsNullOrEmpty(SongTitle)) parts.Add(SongTitle);
            if (!string.IsNullOrEmpty(Artist)) parts.Add(Artist);
            return string.Join("-", parts.ToArray());
        }

        public string Describe()
        {
            List<string> parts = new List<string>();
            if (!string.IsNullOrEmpty(Album)) parts.Add("专辑「" + Album + "」");
            if (!string.IsNullOrEmpty(SongTitle)) parts.Add("歌曲「" + SongTitle + "」");
            if (!string.IsNullOrEmpty(Artist)) parts.Add("歌手「" + Artist + "」");
            return string.Join(" + ", parts.ToArray());
        }
    }

    /// <summary>
    /// 豆包 AI 音频命名解析：根据原始文件名判断是否已经是“专辑-歌曲名-歌手名”
    /// （专辑可省略）的组合，并智能拆分、纠正顺序。
    /// </summary>
    public static class DoubaoAudioNameAi
    {
        private static readonly string[] KnownArtistNames = new string[]
        {
            "周杰伦","林俊杰","陈奕迅","蔡依林","邓紫棋","G.E.M.","五月天","薛之谦","毛不易","李荣浩",
            "王菲","那英","孙燕姿","梁静茹","张杰","汪苏泷","许嵩","徐良","陶喆","王力宏",
            "张学友","刘德华","郭富城","黎明","林宥嘉","田馥甄","陈粒","赵雷","朴树","许巍",
            "周深","单依纯","张韶涵","张惠妹","莫文蔚","任贤齐","伍佰","黄家驹","Beyond","周传雄",
            "刀郎","凤凰传奇","张信哲","齐秦","王杰","刘若英","张靓颖","李宇春","华晨宇","吴青峰",
            "苏打绿","逃跑计划","告五人","房东的猫","隔壁老樊","颜人中","程响","任然","阿冗","海来阿木",
            "腾格尔","韩红","刘欢","孙楠","田震","杨坤","萧敬腾","潘玮柏","王心凌","杨丞琳",
            "S.H.E","飞儿乐团","动力火车","张宇","张震岳","李宗盛","罗大佑","崔健","汪峰","李健",
            "孟庭苇","许茹芸","许美静","辛晓琪","陈淑桦","赵传","姜育恒","苏芮","蔡琴","费玉清",
            "邓丽君","张国荣","梅艳芳","谭咏麟","陈百强","林子祥","叶倩文","陈慧娴","郑秀文","杨千嬅",
            "容祖儿","谢霆锋","古巨基","李克勤","张敬轩","卫兰","侧田","周柏豪","陈柏宇","吴雨霏",
            "薛凯琪","方大同","卢广仲","韦礼安","萧煌奇","曹格","品冠","光良","阿杜","林志炫",
            "张雨生","庾澄庆","伍思凯","黄品源","游鸿明","熊天平","张镐哲","赵咏华","万芳","张清芳",
            "潘越云","齐豫","邝美云","陈洁仪","戴佩妮","蔡健雅","徐佳莹","魏如萱","陈绮贞","张悬",
            "安溥","杨乃文","范晓萱","许哲珮","郭顶","李佳薇","A-Lin","黄丽玲","丁当","郁可唯",
            "张含韵","郭静","卓文萱","曾沛慈","梁文音","郭采洁","黄雅莉","何洁","江映蓉","尚雯婕",
            "谭维维","吉克隽逸","袁娅维","黄霄雲","张碧晨","欧阳娜娜","周兴哲","王贰浪","花粥","陈雪凝",
            "张远","陈楚生","苏醒","王栎鑫","陆虎","弦子","金莎","BY2","Twins","谢安琪",
            "王菀之","张继聪","周兴哲","陶晶莹","徐怀钰","范玮琪","张栋梁","王心凌","汪东城","炎亚纶",
            "Taylor Swift","Ed Sheeran","Adele","Justin Bieber","Bruno Mars","Rihanna","Beyoncé","Beyonce","Katy Perry","Lady Gaga",
            "Coldplay","Maroon 5","Imagine Dragons","OneRepublic","Billie Eilish","Ariana Grande","Selena Gomez","Shawn Mendes","Charlie Puth","Alan Walker",
            "Avicii","Marshmello","The Weeknd","Drake","Eminem","Lana Del Rey","Harry Styles","Olivia Rodrigo","Dua Lipa","Sam Smith",
            "John Legend","Jason Mraz","Michael Jackson","Elvis Presley","The Beatles","Beatles","Queen","Linkin Park","Westlife","Backstreet Boys",
            "Michael Bublé","Michael Buble","Sia","P!nk","Pink","Miley Cyrus","Demi Lovato","Camila Cabello","Halsey","Troye Sivan"
        };

        private static readonly HashSet<string> KnownArtists = BuildKnownArtists();

        private static HashSet<string> BuildKnownArtists()
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string name in KnownArtistNames) set.Add(NormalizeKey(name));
            return set;
        }

        private static string NormalizeKey(string s)
        {
            StringBuilder sb = new StringBuilder();
            foreach (char ch in (s ?? ""))
            {
                if (char.IsWhiteSpace(ch)) continue;
                if (ch == '.' || ch == '·' || ch == '-' || ch == '\'' || ch == '’' || ch == '&') continue;
                sb.Append(char.ToLowerInvariant(ch));
            }
            return sb.ToString();
        }

        private static bool IsKnownArtist(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            return KnownArtists.Contains(NormalizeKey(s));
        }

        private static string SanitizePart(string s)
        {
            string v = DocumentBatchRenamer.SanitizeTitle((s ?? "").Trim());
            v = v.Trim('-', ' ', '_', '.');
            return v;
        }

        private static string CleanToken(string s)
        {
            if (s == null) return "";
            s = s.Trim();
            s = s.Trim('"', '\'', '“', '”', '‘', '’', '《', '》', '「', '」', '『', '』', '【', '】', '[', ']', '(', ')', '（', '）');
            s = Regex.Replace(s, @"^\s*(?:FLAC|MP3|WAV|APE|ALAC|AAC|M4A|OGG|HQ|Hi[- ]?Res|320K|128K|64K|无损|高品|高音质)\s*", "", RegexOptions.IgnoreCase);
            s = s.Trim();
            if (s.Length == 0) return "";
            if (Regex.IsMatch(s, @"^(?:FLAC|MP3|WAV|APE|ALAC|AAC|M4A|OGG|HQ|Hi[- ]?Res|320K|128K|64K|无损|高品|高音质|车载|抖音|DJ版)$", RegexOptions.IgnoreCase)) return "";
            if (Regex.IsMatch(s, @"^[\W_]+$")) return "";
            return s.Trim();
        }

        private static string StripDecorations(string s)
        {
            string w = (s ?? "").Trim();
            w = Regex.Replace(w, @"^\s*(?:Track|曲目|序号)\s*\d+\s*[-–—－.:：]?\s*", "", RegexOptions.IgnoreCase);
            w = Regex.Replace(w, @"^\s*(?:\[\d{1,3}\]|\(\d{1,3}\)|（\d{1,3}）|【\d{1,3}】)\s*", "");
            w = Regex.Replace(w, @"^\s*\d{1,3}\s*[\.、\)）:：\-–—－]\s*", "");
            w = Regex.Replace(w, @"^\s*\d{1,3}\s+", "");
            string quality = @"[\[\(（【]\s*(?:FLAC|MP3|WAV|APE|ALAC|AAC|M4A|OGG|HQ|Hi[- ]?Res|320K|128K|64K|无损|高品质|高音质|车载|抖音)\s*[\]\)）】]";
            for (int i = 0; i < 3; i++)
            {
                string next = Regex.Replace(w, "^\\s*" + quality + "\\s*", "", RegexOptions.IgnoreCase);
                next = Regex.Replace(next, "\\s*" + quality + "\\s*$", "", RegexOptions.IgnoreCase);
                if (next == w) break;
                w = next.Trim();
            }
            return w.Trim();
        }

        private static List<string> SplitTokens(string s)
        {
            List<string> list = new List<string>();
            if (string.IsNullOrEmpty(s)) return list;
            string pattern = @"\s+[-–—－]\s+|(?<=[^\x00-\x7F])[-–—－]+|[-–—－]+(?=[^\x00-\x7F])|(?<![A-Za-z0-9])[-–—－]+(?![A-Za-z0-9])|[_\|｜]+";
            string[] parts = Regex.Split(s, pattern);
            foreach (string p in parts)
            {
                string t = CleanToken(p);
                if (t.Length == 0) continue;
                // 纯英文“Artist Name-Song Name”这类两侧均含空格的连字符，按分隔符处理
                if (t.IndexOf(' ') >= 0 && Regex.IsMatch(t, @"[A-Za-z].*[-–—－].*[A-Za-z]") && !IsKnownArtist(t))
                {
                    string[] sub = Regex.Split(t, "[-–—－]+");
                    if (sub.Length > 1)
                    {
                        foreach (string x in sub)
                        {
                            string st = CleanToken(x);
                            if (st.Length > 0) list.Add(st);
                        }
                        continue;
                    }
                }
                list.Add(t);
            }
            return list;
        }

        private static bool LooksLikeSongVersion(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            return Regex.IsMatch(s, @"[\(（\[]|(?i:live|现场|伴奏|remix|dj|feat|ft\.|版)");
        }

        private static void AssignPair(string first, string second, AudioNameAnalysis a)
        {
            bool firstArtist = IsKnownArtist(first);
            bool secondArtist = IsKnownArtist(second);
            if (firstArtist && !secondArtist)
            {
                a.Artist = first;
                a.SongTitle = second;
                a.AlreadyCanonical = false;
                return;
            }
            if (secondArtist && !firstArtist)
            {
                a.SongTitle = first;
                a.Artist = second;
                a.AlreadyCanonical = true;
                return;
            }
            bool firstVersion = LooksLikeSongVersion(first);
            bool secondVersion = LooksLikeSongVersion(second);
            if (firstVersion && !secondVersion)
            {
                a.SongTitle = first;
                a.Artist = second;
                a.AlreadyCanonical = true;
                return;
            }
            if (secondVersion && !firstVersion)
            {
                a.Artist = first;
                a.SongTitle = second;
                a.AlreadyCanonical = false;
                return;
            }
            // 常见的下载文件名多为“歌手 - 歌曲名”，默认按此拆分并调整为“歌曲名-歌手名”
            a.Artist = first;
            a.SongTitle = second;
            a.AlreadyCanonical = false;
        }

        private static void AssignArtistsFromSpaces(string work, AudioNameAnalysis a)
        {
            List<string> sorted = new List<string>(KnownArtistNames);
            sorted.Sort(delegate(string x, string y) { return y.Length.CompareTo(x.Length); });
            foreach (string name in sorted)
            {
                if (work.Length <= name.Length + 1) continue;
                if (work.StartsWith(name + " ", StringComparison.OrdinalIgnoreCase))
                {
                    string rest = work.Substring(name.Length + 1).Trim();
                    if (rest.Length > 0)
                    {
                        a.Artist = CleanToken(name);
                        a.SongTitle = CleanToken(rest);
                        a.AlreadyCanonical = false;
                        return;
                    }
                }
                if (work.EndsWith(" " + name, StringComparison.OrdinalIgnoreCase))
                {
                    string rest = work.Substring(0, work.Length - name.Length - 1).Trim();
                    if (rest.Length > 0)
                    {
                        a.SongTitle = CleanToken(rest);
                        a.Artist = CleanToken(name);
                        a.AlreadyCanonical = true;
                        return;
                    }
                }
            }
        }

        public static AudioNameAnalysis Analyze(string fileName)
        {
            AudioNameAnalysis a = new AudioNameAnalysis();
            string stem = Path.GetFileNameWithoutExtension(fileName == null ? "" : fileName);
            if (stem.Trim().Length == 0) return a;
            string work = StripDecorations(stem);

            // 1. 优先识别“歌手：xxx / 专辑：xxx / 歌曲：xxx”等带标签写法
            string labelKeys = @"专辑|專輯|唱片|歌曲|歌名|曲名|标题|标题名|歌手|艺人|演唱者|艺术家|演唱|Album|Song|Title|Artist|Singer";
            Regex labelRx = new Regex(@"(?<k>" + labelKeys + @")\s*[:：=]\s*(?<v>[^\-–—－—_|｜\[\]【】\(\)（）<>《》]+?)(?=\s+(?:" + labelKeys + @")\s*[:：=]|[\-–—－—_|｜\[\]【】\(\)（）<>《》]|$)", RegexOptions.IgnoreCase);
            foreach (Match m in labelRx.Matches(work))
            {
                string k = m.Groups["k"].Value.Trim().ToLowerInvariant();
                string v = CleanToken(m.Groups["v"].Value);
                if (v.Length == 0) continue;
                a.UsedLabels = true;
                if (k.StartsWith("专辑") || k == "專輯" || k == "唱片" || k == "album")
                {
                    if (a.Album.Length == 0) a.Album = v;
                }
                else if (k.StartsWith("歌曲") || k.StartsWith("歌名") || k.StartsWith("曲名") || k.StartsWith("标题") || k == "song" || k == "title")
                {
                    if (a.SongTitle.Length == 0) a.SongTitle = v;
                }
                else
                {
                    if (a.Artist.Length == 0) a.Artist = v;
                }
            }
            if (a.UsedLabels) work = labelRx.Replace(work, " ");

            List<string> tokens = SplitTokens(work);
            if (tokens.Count == 0) tokens.Add(CleanToken(work));

            if (a.UsedLabels)
            {
                // 去掉标签后剩余部分用来补齐缺失字段
                if (tokens.Count == 1)
                {
                    string only = tokens[0];
                    if (a.SongTitle.Length == 0 && a.Artist.Length > 0) a.SongTitle = only;
                    else if (a.Artist.Length == 0 && a.SongTitle.Length > 0 && a.Album.Length > 0) a.Artist = only;
                    else if (a.Artist.Length == 0 && a.SongTitle.Length > 0) a.Artist = only;
                    else if (a.Album.Length == 0 && a.SongTitle.Length > 0 && a.Artist.Length > 0) a.Album = only;
                    else if (a.SongTitle.Length == 0) a.SongTitle = only;
                }
                else if (tokens.Count == 2)
                {
                    if (a.SongTitle.Length == 0 && a.Artist.Length == 0) AssignPair(tokens[0], tokens[1], a);
                    else if (a.Artist.Length == 0) a.Artist = tokens[0];
                    else if (a.SongTitle.Length == 0) a.SongTitle = tokens[0];
                    else if (a.Album.Length == 0) a.Album = tokens[0];
                }
                else if (tokens.Count >= 3)
                {
                    if (a.SongTitle.Length == 0) a.SongTitle = tokens[0];
                    if (a.Artist.Length == 0) a.Artist = tokens[1];
                    if (a.Album.Length == 0) a.Album = tokens[2];
                }
                a.UsedLabels = true;
                a.AlreadyCanonical = false;
            }
            else if (tokens.Count == 1)
            {
                string only = tokens[0];
                if (only.Length > 0) AssignArtistsFromSpaces(only, a);
                if (a.SongTitle.Length == 0) a.SongTitle = only;
            }
            else if (tokens.Count == 2)
            {
                AssignPair(tokens[0], tokens[1], a);
            }
            else if (tokens.Count == 3)
            {
                string t0 = tokens[0], t1 = tokens[1], t2 = tokens[2];
                bool a0 = IsKnownArtist(t0), a1 = IsKnownArtist(t1), a2 = IsKnownArtist(t2);
                if (a0 && !a2)
                {
                    // 歌手-专辑-歌曲
                    a.Artist = t0; a.Album = t1; a.SongTitle = t2; a.AlreadyCanonical = false;
                }
                else if (a2 && !a0)
                {
                    // 专辑-歌曲-歌手（目标格式）
                    a.Album = t0; a.SongTitle = t1; a.Artist = t2; a.AlreadyCanonical = true;
                }
                else if (a1 && !a0 && !a2)
                {
                    // 歌曲-歌手-专辑
                    a.SongTitle = t0; a.Artist = t1; a.Album = t2; a.AlreadyCanonical = false;
                }
                else if (LooksLikeSongVersion(t2) && !LooksLikeSongVersion(t0) && !LooksLikeSongVersion(t1))
                {
                    a.Artist = t0; a.Album = t1; a.SongTitle = t2; a.AlreadyCanonical = false;
                }
                else
                {
                    // 未命中已知歌手时，三段的“专辑-歌曲-歌手”结构视为已符合目标组合
                    a.Album = t0; a.SongTitle = t1; a.Artist = t2; a.AlreadyCanonical = true;
                }
            }
            else if (tokens.Count >= 4)
            {
                int last = tokens.Count - 1;
                string first = tokens[0];
                string tail = tokens[last];
                bool firstArtist = IsKnownArtist(first);
                bool lastArtist = IsKnownArtist(tail);
                if (firstArtist && !lastArtist)
                {
                    a.Artist = first;
                    a.Album = tokens[1];
                    List<string> songParts = new List<string>();
                    for (int i = 2; i < tokens.Count; i++) songParts.Add(tokens[i]);
                    a.SongTitle = string.Join("-", songParts.ToArray());
                    a.AlreadyCanonical = false;
                }
                else if (lastArtist && !firstArtist)
                {
                    a.Album = first;
                    List<string> songParts = new List<string>();
                    for (int i = 1; i < last; i++) songParts.Add(tokens[i]);
                    a.SongTitle = string.Join("-", songParts.ToArray());
                    a.Artist = tail;
                    a.AlreadyCanonical = true;
                }
                else
                {
                    a.Album = first;
                    List<string> songParts = new List<string>();
                    for (int i = 1; i < last; i++) songParts.Add(tokens[i]);
                    a.SongTitle = string.Join("-", songParts.ToArray());
                    a.Artist = tail;
                    a.AlreadyCanonical = true;
                }
            }

            a.Album = SanitizePart(a.Album);
            a.SongTitle = SanitizePart(a.SongTitle);
            a.Artist = SanitizePart(a.Artist);
            if (!a.IsComplete) a.AlreadyCanonical = false;
            return a;
        }
    }

    /// <summary>音频重命名的多选组成项（与图片重命名一致）。</summary>
    public class AudioRenameOptions
    {
        public bool UsePrefix = false;
        public string Prefix = "";
        public bool UseSuffix = false;
        public string Suffix = "";
        public bool UseDate = true;
        public bool UseFolderName = false;
        public bool UseNumber = true;

        public bool AnySelected
        {
            get { return UsePrefix || UseSuffix || UseDate || UseFolderName || UseNumber; }
        }
    }

    public class AudioBatchPlan
    {
        public string Root;
        public bool IncludeSub;
        public bool UsePrefix = false;
        public string Prefix = "";
        public bool UseSuffix = false;
        public string Suffix = "";
        public bool UseDate = true;
        public bool UseFolderName = false;
        public bool UseNumber = true;
        public List<AudioRenameItem> Items = new List<AudioRenameItem>();
        public List<string> Warnings = new List<string>();
        public int TotalAudios;
        public int RenamableCount;
        public int SkippedCount;

        public string GetPatternText()
        {
            List<string> parts = new List<string>();
            if (UsePrefix) parts.Add("前缀" + (string.IsNullOrEmpty(Prefix) ? "" : "（" + Prefix + "）"));
            if (UseDate) parts.Add("日期");
            if (UseFolderName) parts.Add("文件夹");
            if (UseSuffix) parts.Add("后缀" + (string.IsNullOrEmpty(Suffix) ? "" : "（" + Suffix + "）"));
            if (UseNumber) parts.Add("数字");
            string ai = "豆包 AI（专辑-歌曲名-歌手名，专辑可省略）";
            if (parts.Count == 0) return ai;
            return ai + " + " + string.Join(" + ", parts.ToArray());
        }

        public string GetPatternShortText()
        {
            List<string> parts = new List<string>();
            if (UsePrefix) parts.Add("前缀");
            if (UseDate) parts.Add("日期");
            if (UseFolderName) parts.Add("文件夹名");
            if (UseSuffix) parts.Add("后缀");
            if (UseNumber) parts.Add("数字");
            if (parts.Count == 0) return "豆包AI命名";
            return "豆包AI_" + string.Join("_", parts.ToArray());
        }
    }

    /// <summary>按所选组成项（前缀 / 日期 / 文件夹 / 后缀 / 数字）批量重命名音频文件。</summary>
    public static class AudioBatchRenamer
    {
        private static readonly HashSet<string> AudioExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".mp3", ".wav", ".wma", ".flac", ".aac", ".m4a", ".m4b", ".ogg", ".opus",
            ".ape", ".aiff", ".aif", ".amr", ".mka", ".ac3", ".mid", ".midi", ".dsf", ".dff"
        };

        public static bool IsSupportedAudio(string path)
        {
            return AudioExts.Contains(Path.GetExtension(path));
        }

        private static void EnsureDir(string dir, bool includeSub, List<string> files, List<string> warnings, CancellationToken ct)
        {
            Stack<string> stack = new Stack<string>();
            stack.Push(dir);
            while (stack.Count > 0)
            {
                ct.ThrowIfCancellationRequested();
                string cur = stack.Pop();
                string[] fs = null;
                try { fs = Directory.GetFiles(cur); }
                catch (Exception ex)
                {
                    if (warnings.Count < 20) warnings.Add("无法访问文件夹：" + cur + "（" + ex.Message + "）");
                }
                if (fs != null)
                {
                    foreach (string f in fs)
                    {
                        ct.ThrowIfCancellationRequested();
                        string name = Path.GetFileName(f);
                        if (name.StartsWith("~$") || name.StartsWith("~ruing_")) continue;
                        if (!IsSupportedAudio(f)) continue;
                        FileAttributes attr;
                        try { attr = File.GetAttributes(f); }
                        catch { continue; }
                        if ((attr & FileAttributes.System) != 0 || (attr & FileAttributes.Hidden) != 0) continue;
                        files.Add(f);
                    }
                }
                if (!includeSub) continue;
                string[] dirs = null;
                try { dirs = Directory.GetDirectories(cur); }
                catch { dirs = null; }
                if (dirs == null) continue;
                foreach (string d in dirs)
                {
                    try
                    {
                        FileAttributes da = File.GetAttributes(d);
                        if ((da & FileAttributes.ReparsePoint) != 0) continue;
                        if ((da & FileAttributes.System) != 0) continue;
                        stack.Push(d);
                    }
                    catch { }
                }
            }
        }

        private static string GetFolderPart(string folder)
        {
            string raw = "";
            try
            {
                raw = Path.GetFileName(folder.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
                if (string.IsNullOrEmpty(raw))
                {
                    string root = Path.GetPathRoot(folder);
                    if (!string.IsNullOrEmpty(root))
                        raw = root.TrimEnd('\\', '/').Replace(":", "");
                }
            }
            catch { }
            string s = DocumentBatchRenamer.SanitizeTitle(raw);
            return s.Length == 0 ? "根目录" : s;
        }

        private static string BuildBaseName(AudioRenameItem it, AudioRenameOptions opt)
        {
            List<string> parts = new List<string>();
            if (opt.UsePrefix)
            {
                string prefix = DocumentBatchRenamer.SanitizeTitle(opt.Prefix);
                if (prefix.Length > 0) parts.Add(prefix);
            }
            if (it != null && it.AiMatched && !string.IsNullOrEmpty(it.AiBaseName))
                parts.Add(it.AiBaseName);
            if (opt.UseDate) parts.Add(it.DateKey);
            if (opt.UseFolderName) parts.Add(it.FolderPart);
            if (opt.UseSuffix)
            {
                string suffix = DocumentBatchRenamer.SanitizeTitle(opt.Suffix);
                if (suffix.Length > 0) parts.Add(suffix);
            }
            return string.Join("_", parts.ToArray());
        }

        private static string BuildOptionNote(AudioRenameOptions opt)
        {
            List<string> parts = new List<string>();
            if (opt.UsePrefix) parts.Add("前缀");
            if (opt.UseDate) parts.Add("文件修改日期");
            if (opt.UseFolderName) parts.Add("文件夹");
            if (opt.UseSuffix) parts.Add("后缀");
            if (opt.UseNumber) parts.Add("数字");
            return string.Join(" + ", parts.ToArray());
        }

        private static string BuildItemNote(AudioRenameItem it, AudioRenameOptions opt)
        {
            bool hasOptions = opt.AnySelected;
            if (it != null && it.AiMatched)
            {
                string aiText = "豆包 AI：" + (it.Album.Length > 0 ? "专辑「" + it.Album + "」 + " : "") +
                                "歌曲「" + it.SongTitle + "」 + 歌手「" + it.Artist + "」";
                if (!hasOptions) return aiText + " → " + it.AiBaseName;
                return aiText + "；附加选项：" + BuildOptionNote(opt);
            }
            if (hasOptions) return "附加选项：" + BuildOptionNote(opt) + "（豆包 AI 未识别出歌手）";
            return "跳过：豆包 AI 未能从原文件名识别歌曲名和歌手名";
        }

        public static AudioBatchPlan BuildPlan(string root, bool includeSub, AudioRenameOptions options, IProgress<string> status, IProgress<int> progress, CancellationToken ct)
        {
            if (options == null) options = new AudioRenameOptions();
            AudioBatchPlan plan = new AudioBatchPlan();
            plan.Root = root;
            plan.IncludeSub = includeSub;
            plan.UsePrefix = options.UsePrefix;
            plan.Prefix = (options.Prefix ?? "").Trim();
            plan.UseSuffix = options.UseSuffix;
            plan.Suffix = (options.Suffix ?? "").Trim();
            plan.UseDate = options.UseDate;
            plan.UseFolderName = options.UseFolderName;
            plan.UseNumber = options.UseNumber;
            if (status != null) status.Report("正在查找音频…");
            List<string> files = new List<string>();
            EnsureDir(root, includeSub, files, plan.Warnings, ct);
            files.Sort(StringComparer.OrdinalIgnoreCase);
            plan.TotalAudios = files.Count;
            if (files.Count == 0)
            {
                if (progress != null) progress.Report(100);
                if (status != null) status.Report("未找到支持的音频文件。");
                return plan;
            }

            for (int i = 0; i < files.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                string path = files[i];
                string name = Path.GetFileName(path);
                if (status != null)
                    status.Report(string.Format("正在读取音频信息（{0}/{1}）：{2}", i + 1, files.Count, name));

                AudioRenameItem item = new AudioRenameItem();
                item.OldPath = path;
                item.OldName = name;
                item.Folder = Path.GetDirectoryName(path);
                item.FolderPart = GetFolderPart(item.Folder);

                DateTime dt;
                try { dt = File.GetLastWriteTime(path); }
                catch { dt = DateTime.MinValue; }
                if (dt == DateTime.MinValue || dt.Year < 1900 || dt.Year > 2200)
                {
                    item.CanRename = false;
                    item.Note = "跳过：无法读取音频日期";
                    plan.Items.Add(item);
                    if (progress != null) progress.Report((int)((i + 1) * 85L / files.Count));
                    continue;
                }

                item.TakenDate = dt;
                item.DateKey = dt.ToString("yyyyMMdd", CultureInfo.InvariantCulture);

                // 豆包 AI 根据原始文件名判断“专辑-歌曲名-歌手名”（专辑可省略）的组成
                AudioNameAnalysis guess = DoubaoAudioNameAi.Analyze(name);
                item.Album = guess.Album;
                item.SongTitle = guess.SongTitle;
                item.Artist = guess.Artist;
                item.AiMatched = guess.IsComplete;
                item.AlreadyCanonical = guess.AlreadyCanonical;
                item.AiBaseName = guess.IsComplete ? guess.GetBaseName() : "";

                bool hasOptions = options.AnySelected;
                if (guess.IsComplete)
                {
                    if (guess.AlreadyCanonical && !hasOptions)
                    {
                        item.CanRename = false;
                        item.Note = "豆包 AI 判断已是“" + (item.Album.Length > 0 ? "专辑-歌曲名-歌手名" : "歌曲名-歌手名") + "”组合，无需重命名";
                    }
                    else
                    {
                        item.CanRename = true;
                        item.Note = BuildItemNote(item, options);
                    }
                }
                else if (!hasOptions)
                {
                    item.CanRename = false;
                    item.Note = "跳过：豆包 AI 未能从原文件名识别歌曲名和歌手名";
                }
                else
                {
                    // 勾选了传统多选项时保留原有重命名能力；AI 无法拆分时仅按所选选项组合
                    item.CanRename = true;
                    item.Note = BuildItemNote(item, options);
                }
                plan.Items.Add(item);
                if (progress != null) progress.Report((int)((i + 1) * 85L / files.Count));
            }

            // 每个文件夹内根据所选组成项生成目标文件名；勾选“数字”时自动按序号去重
            IEnumerable<IGrouping<string, AudioRenameItem>> folderGroups = plan.Items
                .GroupBy(delegate(AudioRenameItem x) { return x.Folder; }, StringComparer.OrdinalIgnoreCase);
            foreach (IGrouping<string, AudioRenameItem> fg in folderGroups)
            {
                ct.ThrowIfCancellationRequested();
                string folder = fg.Key;
                List<AudioRenameItem> cands = fg.Where(delegate(AudioRenameItem x) { return x.CanRename; }).ToList();
                if (cands.Count == 0) continue;

                HashSet<string> reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                try
                {
                    foreach (string entry in Directory.GetFileSystemEntries(folder))
                        reserved.Add(Path.GetFileName(entry));
                }
                catch { }
                foreach (AudioRenameItem it in cands) reserved.Remove(it.OldName);

                if (options.UseNumber)
                {
                    foreach (IGrouping<string, AudioRenameItem> pg in cands.GroupBy(delegate(AudioRenameItem x) { return BuildBaseName(x, options); })
                                                                         .OrderBy(delegate(IGrouping<string, AudioRenameItem> g) { return g.Key; }, StringComparer.OrdinalIgnoreCase))
                    {
                        string prefix = pg.Key;
                        List<AudioRenameItem> ordered = pg.OrderBy(delegate(AudioRenameItem x) { return x.TakenDate; })
                                                           .ThenBy(delegate(AudioRenameItem x) { return x.OldName; }, StringComparer.OrdinalIgnoreCase)
                                                           .ToList();
                        int seq = 1;
                        foreach (AudioRenameItem it in ordered)
                        {
                            ct.ThrowIfCancellationRequested();
                            string ext = Path.GetExtension(it.OldName);
                            string candidate = "";
                            while (true)
                            {
                                string num = DocumentBatchRenamer.FormatSequenceNumber(seq);
                                candidate = (prefix.Length > 0 ? prefix + num : num) + ext;
                                seq++;
                                if (!reserved.Contains(candidate)) break;
                                if (seq > 999999) break;
                            }
                            it.NewName = candidate;
                            it.TargetPath = Path.Combine(folder, candidate);
                            reserved.Add(candidate);
                            if (string.Equals(candidate, it.OldName, StringComparison.Ordinal))
                            {
                                it.CanRename = false;
                                it.Note = it.AiMatched ? "跳过：文件名已是目标格式（“" + it.AiBaseName + "”）" : "跳过：文件名已是目标格式";
                            }
                        }
                    }
                }
                else
                {
                    List<AudioRenameItem> ordered = cands.OrderBy(delegate(AudioRenameItem x) { return x.TakenDate; })
                                                          .ThenBy(delegate(AudioRenameItem x) { return x.OldName; }, StringComparer.OrdinalIgnoreCase)
                                                          .ToList();
                    foreach (AudioRenameItem it in ordered)
                    {
                        ct.ThrowIfCancellationRequested();
                        string ext = Path.GetExtension(it.OldName);
                        string prefix = BuildBaseName(it, options);
                        if (prefix.Length == 0)
                        {
                            it.CanRename = false;
                            it.Note = "跳过：未选择重命名组成项";
                            continue;
                        }
                        string candidate = prefix + ext;
                        it.NewName = candidate;
                        it.TargetPath = Path.Combine(folder, candidate);
                        if (reserved.Contains(candidate))
                        {
                            it.CanRename = false;
                            it.Note = "跳过：目标文件名重复（可勾选“数字”去重）";
                            continue;
                        }
                        reserved.Add(candidate);
                        if (string.Equals(candidate, it.OldName, StringComparison.Ordinal))
                        {
                            it.CanRename = false;
                            it.Note = it.AiMatched ? "跳过：文件名已是目标格式（“" + it.AiBaseName + "”）" : "跳过：文件名已是目标格式";
                        }
                    }
                }
            }

            plan.RenamableCount = plan.Items.Count(delegate(AudioRenameItem x) { return x.CanRename; });
            plan.SkippedCount = plan.TotalAudios - plan.RenamableCount;
            if (progress != null) progress.Report(100);
            if (status != null) status.Report(string.Format("音频信息读取完成：共 {0} 个音频，可重命名 {1} 个。", plan.TotalAudios, plan.RenamableCount));
            return plan;
        }

        /// <summary>两阶段重命名：先全部改为同目录临时名，再改为目标名；失败时尽力回滚。</summary>
        public static BatchRenameResult Execute(List<AudioRenameItem> items)
        {
            BatchRenameResult result = new BatchRenameResult();
            List<AudioRenameItem> work = new List<AudioRenameItem>();
            foreach (AudioRenameItem it in items)
            {
                if (it == null || !it.CanRename) continue;
                if (!File.Exists(it.OldPath)) continue;
                work.Add(it);
            }
            if (work.Count == 0) { result.Success = true; return result; }

            Dictionary<string, string> temps = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (AudioRenameItem it in work)
                {
                    string tmp = Path.Combine(it.Folder, "~ruing_aud_" + Guid.NewGuid().ToString("N") + ".tmp");
                    File.Move(it.OldPath, tmp);
                    temps[it.OldPath] = tmp;
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                foreach (KeyValuePair<string, string> kv in temps)
                {
                    try { if (File.Exists(kv.Value)) File.Move(kv.Value, kv.Key); }
                    catch { ok = false; }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            List<AudioRenameItem> done = new List<AudioRenameItem>();
            try
            {
                foreach (AudioRenameItem it in work)
                {
                    string tmp = temps[it.OldPath];
                    File.Move(tmp, it.TargetPath);
                    done.Add(it);
                }
            }
            catch (Exception ex)
            {
                bool ok = true;
                for (int i = done.Count - 1; i >= 0; i--)
                {
                    AudioRenameItem d = done[i];
                    try { File.Move(d.TargetPath, temps[d.OldPath]); }
                    catch { ok = false; }
                }
                for (int i = work.Count - 1; i >= 0; i--)
                {
                    AudioRenameItem w = work[i];
                    string tmp;
                    if (temps.TryGetValue(w.OldPath, out tmp))
                    {
                        try { if (File.Exists(tmp)) File.Move(tmp, w.OldPath); }
                        catch { ok = false; }
                    }
                }
                result.Success = false;
                result.Error = ex.Message + (ok ? "（已恢复原状）" : "（部分文件未能恢复，请手动检查）");
                return result;
            }

            result.Success = true;
            foreach (AudioRenameItem it in work)
                result.Renamed.Add(new KeyValuePair<string, string>(it.OldPath, it.TargetPath));
            return result;
        }
    }

    /// <summary>批量重命名图片预览与确认对话框。</summary>
    public class ImageRenamePreviewForm : Form
    {
        private DataGridView grid;
        public List<ImageRenameItem> SelectedItems = new List<ImageRenameItem>();

        public ImageRenamePreviewForm(ImageBatchPlan plan)
        {
            Text = "批量重命名图片 - 预览";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(1060, 600);
            MinimumSize = new Size(820, 440);
            Font = new Font("Microsoft YaHei UI", 9.5F);
            BackColor = UiPalette.Bg;
            MinimizeBox = false;
            MaximizeBox = true;
            ShowInTaskbar = false;

            Panel topPanel = new Panel();
            topPanel.Dock = DockStyle.Top;
            topPanel.Height = 84;
            topPanel.BackColor = UiPalette.Bg;
            topPanel.Padding = new Padding(14, 8, 14, 6);

            Label lblInfo = new Label();
            lblInfo.Dock = DockStyle.Fill;
            lblInfo.AutoSize = false;
            lblInfo.TextAlign = ContentAlignment.MiddleLeft;
            string subNote = plan.IncludeSub ? "（包含子文件夹）" : "（仅当前文件夹）";
            lblInfo.Text = string.Format("文件夹：{0} {1}\n共找到 {2} 张图片，可重命名 {3} 张，跳过 {4} 张。请勾选需要重命名的图片，再点击“确认重命名”。\n命名组合（按顺序以下划线连接）：{5}",
                plan.Root, subNote, plan.TotalImages, plan.RenamableCount, plan.SkippedCount, plan.GetPatternText());
            lblInfo.ForeColor = Color.FromArgb(45, 52, 64);
            topPanel.Controls.Add(lblInfo);

            Panel bottomPanel = new Panel();
            bottomPanel.Dock = DockStyle.Bottom;
            bottomPanel.Height = 56;
            bottomPanel.BackColor = UiPalette.Bg;

            grid = new DataGridView();
            grid.Dock = DockStyle.Fill;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
            grid.RowHeadersVisible = false;
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.FixedSingle;
            grid.GridColor = Color.FromArgb(225, 228, 233);
            grid.AutoGenerateColumns = false;
            grid.ColumnHeadersHeight = 34;
            grid.RowTemplate.Height = 28;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            grid.CurrentCellDirtyStateChanged += delegate
            {
                try { if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); }
                catch { }
            };

            DataGridViewCheckBoxColumn colChk = new DataGridViewCheckBoxColumn();
            colChk.HeaderText = "选择";
            colChk.Width = 52;
            colChk.Name = "colChk";
            colChk.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            grid.Columns.Add(colChk);

            DataGridViewTextBoxColumn colOld = new DataGridViewTextBoxColumn();
            colOld.HeaderText = "原文件名";
            colOld.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colOld.FillWeight = 36;
            colOld.MinimumWidth = 180;
            colOld.Name = "colOld";
            colOld.ReadOnly = true;
            grid.Columns.Add(colOld);

            DataGridViewTextBoxColumn colNew = new DataGridViewTextBoxColumn();
            colNew.HeaderText = "新文件名（" + plan.GetPatternShortText() + " + 原后缀）";
            colNew.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colNew.FillWeight = 40;
            colNew.MinimumWidth = 220;
            colNew.Name = "colNew";
            colNew.ReadOnly = true;
            colNew.DefaultCellStyle.ForeColor = Color.FromArgb(0, 110, 200);
            grid.Columns.Add(colNew);

            DataGridViewTextBoxColumn colDate = new DataGridViewTextBoxColumn();
            colDate.HeaderText = "图片日期";
            colDate.Width = 142;
            colDate.Name = "colDate";
            colDate.ReadOnly = true;
            grid.Columns.Add(colDate);

            DataGridViewTextBoxColumn colNote = new DataGridViewTextBoxColumn();
            colNote.HeaderText = "说明";
            colNote.Width = 240;
            colNote.Name = "colNote";
            colNote.ReadOnly = true;
            grid.Columns.Add(colNote);

            grid.SuspendLayout();
            foreach (ImageRenameItem item in plan.Items)
            {
                int idx = grid.Rows.Add();
                DataGridViewRow row = grid.Rows[idx];
                row.Tag = item;
                row.Cells[0].Value = item.CanRename;
                row.Cells[1].Value = item.OldName;
                row.Cells[2].Value = item.CanRename ? item.NewName : "—";
                row.Cells[3].Value = item.TakenDate == DateTime.MinValue ? "—" : item.TakenDate.ToString("yyyy-MM-dd HH:mm:ss");
                row.Cells[4].Value = item.Note ?? "";
                if (!item.CanRename)
                {
                    row.Cells[0].ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 155, 165);
                    row.DefaultCellStyle.BackColor = Color.FromArgb(246, 247, 249);
                }
            }
            grid.ResumeLayout();
            grid.ClearSelection();

            RoundedButton btnOk = new RoundedButton();
            btnOk.Text = "确认重命名";
            btnOk.Size = new Size(124, 36);
            btnOk.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnOk.ForeColor = Color.White;
            btnOk.BackColor = Color.FromArgb(0, 120, 212);
            btnOk.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnOk.Click += btnOk_Click;
            bottomPanel.Controls.Add(btnOk);

            RoundedButton btnCancel = new RoundedButton();
            btnCancel.Text = "取消";
            btnCancel.Size = new Size(92, 36);
            btnCancel.BackColor = Color.FromArgb(237, 242, 247);
            btnCancel.ForeColor = Color.FromArgb(40, 50, 65);
            btnCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnCancel.DialogResult = DialogResult.Cancel;
            bottomPanel.Controls.Add(btnCancel);

            Controls.Add(grid);
            Controls.Add(topPanel);
            Controls.Add(bottomPanel);

            Resize += delegate
            {
                btnOk.Location = new Point(bottomPanel.ClientSize.Width - 14 - btnOk.Width, 10);
                btnCancel.Location = new Point(btnOk.Left - 10 - btnCancel.Width, 10);
            };
            Load += delegate
            {
                btnOk.Location = new Point(bottomPanel.ClientSize.Width - 14 - btnOk.Width, 10);
                btnCancel.Location = new Point(btnOk.Left - 10 - btnCancel.Width, 10);
            };
            CancelButton = btnCancel;
            AcceptButton = btnOk;
            grid.Padding = new Padding(10, 0, 10, 0);
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            grid.EndEdit();
            SelectedItems.Clear();
            foreach (DataGridViewRow row in grid.Rows)
            {
                ImageRenameItem item = row.Tag as ImageRenameItem;
                if (item == null || !item.CanRename) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) SelectedItems.Add(item);
            }
            if (SelectedItems.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一张需要重命名的图片。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    /// <summary>批量重命名文档预览与确认对话框。</summary>
    public class BatchRenamePreviewForm : Form
    {
        private DataGridView grid;
        public List<DocRenameItem> SelectedItems = new List<DocRenameItem>();

        public BatchRenamePreviewForm(BatchPlan plan)
        {
            Text = "批量重命名文档 - 预览";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(980, 600);
            MinimumSize = new Size(780, 440);
            Font = new Font("Microsoft YaHei UI", 9.5F);
            BackColor = UiPalette.Bg;
            MinimizeBox = false;
            MaximizeBox = true;
            ShowInTaskbar = false;

            Panel topPanel = new Panel();
            topPanel.Dock = DockStyle.Top;
            topPanel.Height = 64;
            topPanel.BackColor = UiPalette.Bg;
            topPanel.Padding = new Padding(14, 8, 14, 6);

            Label lblInfo = new Label();
            lblInfo.Dock = DockStyle.Fill;
            lblInfo.AutoSize = false;
            lblInfo.TextAlign = ContentAlignment.MiddleLeft;
            string subNote = plan.IncludeSub ? "（包含子文件夹）" : "（仅当前文件夹）";
            lblInfo.Text = string.Format("文件夹：{0} {1}\n共找到 {2} 个文档，可重命名 {3} 个，跳过 {4} 个。请勾选需要重命名的文档，再点击“确认重命名”。",
                plan.Root, subNote, plan.TotalDocuments, plan.RenamableCount, plan.SkippedCount);
            lblInfo.ForeColor = Color.FromArgb(45, 52, 64);
            topPanel.Controls.Add(lblInfo);

            Panel bottomPanel = new Panel();
            bottomPanel.Dock = DockStyle.Bottom;
            bottomPanel.Height = 56;
            bottomPanel.BackColor = UiPalette.Bg;

            grid = new DataGridView();
            grid.Dock = DockStyle.Fill;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
            grid.RowHeadersVisible = false;
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.FixedSingle;
            grid.GridColor = Color.FromArgb(225, 228, 233);
            grid.AutoGenerateColumns = false;
            grid.ColumnHeadersHeight = 34;
            grid.RowTemplate.Height = 28;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            grid.CurrentCellDirtyStateChanged += delegate
            {
                try { if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); }
                catch { }
            };

            DataGridViewCheckBoxColumn colChk = new DataGridViewCheckBoxColumn();
            colChk.HeaderText = "选择";
            colChk.Width = 52;
            colChk.Name = "colChk";
            colChk.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            grid.Columns.Add(colChk);

            DataGridViewTextBoxColumn colOld = new DataGridViewTextBoxColumn();
            colOld.HeaderText = "原文件名";
            colOld.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colOld.FillWeight = 48;
            colOld.MinimumWidth = 220;
            colOld.Name = "colOld";
            colOld.ReadOnly = true;
            grid.Columns.Add(colOld);

            DataGridViewTextBoxColumn colNew = new DataGridViewTextBoxColumn();
            colNew.HeaderText = "新文件名（标题 + 附加选项 + 原后缀）";
            colNew.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colNew.FillWeight = 52;
            colNew.MinimumWidth = 240;
            colNew.Name = "colNew";
            colNew.ReadOnly = true;
            colNew.DefaultCellStyle.ForeColor = Color.FromArgb(0, 110, 200);
            grid.Columns.Add(colNew);

            DataGridViewTextBoxColumn colNote = new DataGridViewTextBoxColumn();
            colNote.HeaderText = "说明";
            colNote.Width = 180;
            colNote.Name = "colNote";
            colNote.ReadOnly = true;
            grid.Columns.Add(colNote);

            grid.SuspendLayout();
            foreach (DocRenameItem item in plan.Items)
            {
                int idx = grid.Rows.Add();
                DataGridViewRow row = grid.Rows[idx];
                row.Tag = item;
                row.Cells[0].Value = item.DefaultSelected;
                row.Cells[1].Value = item.OldName;
                row.Cells[2].Value = item.CanRename ? item.NewName : "—";
                row.Cells[3].Value = item.Note ?? "";
                if (!item.CanRename)
                {
                    row.Cells[0].ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 155, 165);
                    row.DefaultCellStyle.BackColor = Color.FromArgb(246, 247, 249);
                }
            }
            grid.ResumeLayout();
            grid.ClearSelection();

            RoundedButton btnOk = new RoundedButton();
            btnOk.Text = "确认重命名";
            btnOk.Size = new Size(124, 36);
            btnOk.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnOk.ForeColor = Color.White;
            btnOk.BackColor = Color.FromArgb(0, 120, 212);
            btnOk.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnOk.Click += btnOk_Click;
            bottomPanel.Controls.Add(btnOk);

            RoundedButton btnCancel = new RoundedButton();
            btnCancel.Text = "取消";
            btnCancel.Size = new Size(92, 36);
            btnCancel.BackColor = Color.FromArgb(237, 242, 247);
            btnCancel.ForeColor = Color.FromArgb(40, 50, 65);
            btnCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnCancel.DialogResult = DialogResult.Cancel;
            bottomPanel.Controls.Add(btnCancel);

            Controls.Add(grid);
            Controls.Add(topPanel);
            Controls.Add(bottomPanel);

            Resize += delegate
            {
                btnOk.Location = new Point(bottomPanel.ClientSize.Width - 14 - btnOk.Width, 10);
                btnCancel.Location = new Point(btnOk.Left - 10 - btnCancel.Width, 10);
            };
            Load += delegate
            {
                btnOk.Location = new Point(bottomPanel.ClientSize.Width - 14 - btnOk.Width, 10);
                btnCancel.Location = new Point(btnOk.Left - 10 - btnCancel.Width, 10);
            };
            CancelButton = btnCancel;
            AcceptButton = btnOk;
            grid.Padding = new Padding(10, 0, 10, 0);
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            grid.EndEdit();
            SelectedItems.Clear();
            foreach (DataGridViewRow row in grid.Rows)
            {
                DocRenameItem item = row.Tag as DocRenameItem;
                if (item == null || !item.CanRename) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) SelectedItems.Add(item);
            }
            if (SelectedItems.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一个需要重命名的文档。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    public class MainForm : Form
    {
        private DashedTextBox txtFolder;
        private Button btnBrowse;
        private TabControl mainTabs;
        private TabPage tabDelete;
        private TabPage tabBatch;
        private DashedTextBox txtBatchFolder;
        private Button btnBatchPick;
        private Button btnBatchRename;
        private Button btnBatchCancel;
        private Button btnBatchRescan;
        private Button btnBatchDiscard;
        private Button btnBatchConfirm;
        private Label lblBatchOpt;
        private CheckBox chkDocPrefix;
        private DashedTextBox txtDocPrefix;
        private CheckBox chkDocSuffix;
        private DashedTextBox txtDocSuffix;
        private CheckBox chkDocUseDate;
        private CheckBox chkDocFolder;
        private CheckBox chkDocNumber;
        private DataGridView dgvBatchPreview;
        private RoundedScrollBar vScrollBatchPreview;
        private RoundedScrollBar hScrollBatchPreview;
        private BatchPlan currentBatchPlan;
        private DashedProgressBar batchProgress;
        private Label lblBatchStatus;
        private TabPage tabModifyDoc;
        private DashedTextBox txtDocModifyFolder;
        private Button btnDocModifyPick;
        private Button btnDocModifyStart;
        private Button btnDocModifyCancel;
        private Button btnDocModifyRescan;
        private Button btnDocModifyDiscard;
        private Button btnDocModifyConfirm;
        private Label lblDocModifyDesc;
        private DataGridView dgvDocModifyPreview;
        private RoundedScrollBar vScrollDocModifyPreview;
        private RoundedScrollBar hScrollDocModifyPreview;
        private DocModifyPlan currentDocModifyPlan;
        private DashedProgressBar docModifyProgress;
        private Label lblDocModifyStatus;
        private CancellationTokenSource docModifyCts;
        private bool docModifyBusy = false;
        private TabPage tabImage;
        private DashedTextBox txtImageFolder;
        private Button btnImagePick;
        private Button btnImageRename;
        private Button btnImageCancel;
        private Button btnImageRescan;
        private Button btnImageDiscard;
        private Button btnImageConfirm;
        private DataGridView dgvImagePreview;
        private RoundedScrollBar vScrollImagePreview;
        private RoundedScrollBar hScrollImagePreview;
        private ImageBatchPlan currentImagePlan;
        private Label lblImageOpt;
        private CheckBox chkImgPrefix;
        private DashedTextBox txtImgPrefix;
        private CheckBox chkImgSuffix;
        private DashedTextBox txtImgSuffix;
        private CheckBox chkImgUseDate;
        private CheckBox chkImgUseFolder;
        private CheckBox chkImgUseNumber;
        private DashedProgressBar imageProgress;
        private Label lblImageStatus;
        private TabPage tabAudio;
        private DashedTextBox txtAudioFolder;
        private Button btnAudioPick;
        private Button btnAudioRename;
        private Button btnAudioCancel;
        private Button btnAudioRescan;
        private Button btnAudioDiscard;
        private Button btnAudioConfirm;
        private DataGridView dgvAudioPreview;
        private RoundedScrollBar vScrollAudioPreview;
        private RoundedScrollBar hScrollAudioPreview;
        private AudioBatchPlan currentAudioPlan;
        private Label lblAudioOpt;
        private CheckBox chkAudioPrefix;
        private DashedTextBox txtAudioPrefix;
        private CheckBox chkAudioSuffix;
        private DashedTextBox txtAudioSuffix;
        private CheckBox chkAudioUseDate;
        private CheckBox chkAudioUseFolder;
        private CheckBox chkAudioUseNumber;
        private DashedProgressBar audioProgress;
        private Label lblAudioStatus;
        private TabPage tabEmpty;
        private DashedTextBox txtEmptyFolder;
        private Button btnEmptyPick;
        private Button btnEmptyScan;
        private Button btnEmptyCancel;
        private Button btnEmptyRescan;
        private Button btnEmptyToggle;
        private Button btnEmptyDelete;
        private DataGridView dgvEmpty;
        private RoundedScrollBar vScrollEmpty;
        private RoundedScrollBar hScrollEmpty;
        private DashedProgressBar emptyProgress;
        private Label lblEmptyStatus;
        private CancellationTokenSource emptyCts;
        private bool emptyBusy = false;
        private Button btnScan;
        private Button btnCancel;
        private CancellationTokenSource scanCts;
        private CancellationTokenSource batchCts;
        private CancellationTokenSource imageCts;
        private bool batchBusy = false;
        private bool imageBusy = false;
        private CancellationTokenSource audioCts;
        private bool audioBusy = false;
        private bool resetRequested = false;
        private CheckBox chkSub;
        private CheckBox chkRecycle;
        private DashedProgressBar progressBar;
        private Label lblStatus;
        private Label lblSummary;
        private Panel listHost;
        private Panel folderHost;
        private DataGridView dgv;
        private DataGridView dgvFolders;
        private RoundedScrollBar vScrollFiles;
        private RoundedScrollBar hScrollFiles;
        private RoundedScrollBar vScrollFolders;
        private RoundedScrollBar hScrollFolders;
        private bool syncingScroll = false;
        private Button btnRescan;
        private Button btnToggle;
        private Button btnDelete;

        private const int ColCheck = 0;
        private const int ColAction = 1;
        private const int ColName = 2;
        private const int ColSize = 3;
        private const int ColTime = 4;
        private const int ColFolder = 5;
        private const int ColGroup = 6;

        private const int FColCheck = 0;
        private const int FColAction = 1;
        private const int FColPath = 2;
        private const int FColCount = 3;
        private const int FColSize = 4;
        private const int FColTime = 5;

        private bool scanning = false;
        private string scanRoot = "";
        private List<FileEntry> allEntries = new List<FileEntry>();
        private List<DupGroup> currentGroups = new List<DupGroup>();
        private List<FolderRec> currentFolders = new List<FolderRec>();

        public MainForm(string initialFolder)
        {
            Text = "瑞云管理器 — 本地重复文件 / 重复文件夹检测与清理";
            StartPosition = FormStartPosition.CenterScreen;
            // 根据屏幕可用区域控制窗口尺寸，避免窗口过高把底部操作按钮挤出屏幕
            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            int winW = Math.Min(1160, Math.Max(880, wa.Width - 60));
            int winH = Math.Min(740, Math.Max(520, wa.Height - 80));
            ClientSize = new Size(winW, winH);
            MinimumSize = new Size(Math.Min(900, winW), Math.Min(560, winH + 39));
            MinimizeBox = true;
            MaximizeBox = true;
            FormBorderStyle = FormBorderStyle.Sizable;
            Font = new Font("Microsoft YaHei UI", 9.5F);

            // ============ 顶部标签：重复文件删除（程序原始功能） / 批量重命名文档 / 批量重命名图片 ============
            mainTabs = new ModernTabControl();
            mainTabs.Dock = DockStyle.Fill;
            mainTabs.Font = new Font("Microsoft YaHei UI", 10F);
            mainTabs.DrawMode = TabDrawMode.OwnerDrawFixed;
            mainTabs.SizeMode = TabSizeMode.Fixed;
            mainTabs.Appearance = TabAppearance.FlatButtons;
            mainTabs.TabStop = false;
            mainTabs.ItemSize = new Size(172, 36);
            mainTabs.DrawItem += mainTabs_DrawItem;
            mainTabs.Selecting += delegate(object s, TabControlCancelEventArgs e)
            {
                if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) e.Cancel = true;
            };

            tabDelete = new TabPage("重复文件删除");
            tabDelete.BackColor = UiPalette.Bg;
            tabBatch = new TabPage("批量重命名文档");
            tabBatch.BackColor = UiPalette.Bg;
            tabModifyDoc = new TabPage("批量修改文档");
            tabModifyDoc.BackColor = UiPalette.Bg;
            tabImage = new TabPage("批量重命名图片");
            tabImage.BackColor = UiPalette.Bg;
            tabAudio = new TabPage("批量重命名音频");
            tabAudio.BackColor = UiPalette.Bg;
            tabEmpty = new TabPage("清理空白文件夹");
            tabEmpty.BackColor = UiPalette.Bg;
            mainTabs.TabPages.Add(tabDelete);
            mainTabs.TabPages.Add(tabBatch);
            mainTabs.TabPages.Add(tabModifyDoc);
            mainTabs.TabPages.Add(tabImage);
            mainTabs.TabPages.Add(tabAudio);
            mainTabs.TabPages.Add(tabEmpty);
            Controls.Add(mainTabs);

            Panel main = new Panel();
            main.Dock = DockStyle.Fill;
            tabDelete.Controls.Add(main);

            // ============ 顶部操作区 ============
            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lblFolder = new Label();
            lblFolder.Text = "目标文件夹：";
            lblFolder.AutoSize = true;
            lblFolder.Location = new Point(12, 16);
            top.Controls.Add(lblFolder);

            txtFolder = new DashedTextBox();
            txtFolder.Location = new Point(108, 10);
            txtFolder.ReadOnly = true;
                        txtFolder.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            top.Controls.Add(txtFolder);

            btnBrowse = new RoundedButton();
            btnBrowse.Text = "选择文件夹…";
            btnBrowse.Size = new Size(126, 31);
            btnBrowse.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnBrowse.Click += btnBrowse_Click;
            top.Controls.Add(btnBrowse);

            btnScan = new RoundedButton();
            btnScan.Text = "开始扫描";
            btnScan.Size = new Size(126, 34);
            btnScan.Location = new Point(108, 52);
            btnScan.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnScan.ForeColor = Color.White;
            btnScan.BackColor = Color.FromArgb(0, 120, 212);
            btnScan.FlatStyle = FlatStyle.Flat;
            btnScan.FlatAppearance.BorderSize = 0;
            btnScan.Click += btnScan_Click;
            top.Controls.Add(btnScan);

            btnCancel = new RoundedButton();
            btnCancel.Text = "终止操作";
            btnCancel.Size = new Size(110, 34);
            btnCancel.Location = new Point(244, 52);
            btnCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnCancel.BackColor = UiPalette.Surface;
            btnCancel.FlatStyle = FlatStyle.Flat;
            btnCancel.FlatAppearance.BorderSize = 1;
            btnCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnCancel.Click += btnCancel_Click;
            top.Controls.Add(btnCancel);

            ToolTip cancelTip = new ToolTip();
            cancelTip.SetToolTip(btnCancel, "终止当前操作，并将程序恢复到初始状态（不会退出程序）");

            chkSub = new ModernCheckBox();
            chkSub.Text = "包含子文件夹";
            chkSub.AutoSize = true;
            chkSub.Checked = true;
            chkSub.Location = new Point(370, 59);
            top.Controls.Add(chkSub);

            chkRecycle = new ModernCheckBox();
            chkRecycle.Text = "删除时移入回收站（推荐，可恢复）";
            chkRecycle.AutoSize = true;
            chkRecycle.Checked = true;
            chkRecycle.Location = new Point(502, 59);
            top.Controls.Add(chkRecycle);

            // ============ 列表区（无页签：重复文件列表 + 下方按需显示的可整体删除文件夹列表） ============
            listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;

            dgv = CreateFileGrid();
            WrapGrid(listHost, dgv, out vScrollFiles, out hScrollFiles);

            folderHost = new Panel();
            folderHost.Dock = DockStyle.Bottom;
            folderHost.Height = 0;
            folderHost.Visible = false;
            folderHost.Padding = new Padding(0, 1, 0, 0);
            folderHost.BackColor = Color.FromArgb(208, 214, 222);

            dgvFolders = CreateFolderGrid();
            WrapGrid(folderHost, dgvFolders, out vScrollFolders, out hScrollFolders);
            listHost.Controls.Add(folderHost);

            // ============ 底部状态与操作区 ============
            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblSummary = new Label();
            lblSummary.Text = "请选择目标文件夹，然后点击“开始扫描”。";
            lblSummary.AutoSize = false;
            lblSummary.Size = new Size(620, 24);
            lblSummary.Location = new Point(12, 10);
            lblSummary.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            bottom.Controls.Add(lblSummary);

            lblStatus = new Label();
            lblStatus.Text = "就绪";
            lblStatus.AutoSize = false;
            lblStatus.Size = new Size(620, 20);
            lblStatus.Location = new Point(12, 44);
            lblStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblStatus.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            bottom.Controls.Add(lblStatus);

            btnRescan = new RoundedButton();
            btnRescan.Text = "重新扫描";
            btnRescan.Size = new Size(110, 38);
            btnRescan.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnRescan.Click += btnRescan_Click;
            bottom.Controls.Add(btnRescan);
            btnRescan.BringToFront();

            btnToggle = new RoundedButton();
            btnToggle.Text = "选择 / 取消";
            btnToggle.Size = new Size(120, 38);
            btnToggle.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnToggle.Click += btnToggle_Click;
            bottom.Controls.Add(btnToggle);
            btnToggle.BringToFront();

            btnDelete = new RoundedButton();
            btnDelete.Text = "确认删除";
            btnDelete.Size = new Size(130, 38);
            btnDelete.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnDelete.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnDelete.ForeColor = Color.White;
            btnDelete.BackColor = Color.FromArgb(196, 43, 28);
            btnDelete.FlatStyle = FlatStyle.Flat;
            btnDelete.FlatAppearance.BorderSize = 0;
            btnDelete.Click += btnDelete_Click;
            bottom.Controls.Add(btnDelete);
            btnDelete.BringToFront();
            lblSummary.SendToBack();
            lblStatus.SendToBack();

            ToolTip tips = new ToolTip();
            tips.SetToolTip(btnRescan, "用当前目标文件夹和选项重新扫描一遍");
            tips.SetToolTip(btnToggle, "一键勾选 / 取消勾选所有推荐删除项");
            tips.SetToolTip(btnDelete, "删除已勾选的重复文件或文件夹（会再次确认）");

            UpdateButtonStates();

            // ============ 进度条区（位于文件列表下方） ============
            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            progressBar = new DashedProgressBar();
            progressBar.Minimum = 0;
            progressBar.Maximum = 100;
            progressBar.Value = 0;
            progressBar.Location = new Point(12, 5);
            progressBar.Size = new Size(1136, 16);
            progressBar.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(progressBar);
            progressPanel.Resize += delegate
            {
                progressBar.Location = new Point(12, 5);
                progressBar.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            main.Controls.Add(listHost);
            main.Controls.Add(top);
            main.Controls.Add(progressPanel);
            main.Controls.Add(bottom);

            BuildBatchPage();
            BuildDocModifyPage();
            BuildImagePage();
            BuildAudioPage();
            BuildEmptyPage();
            UpdateButtonStates();
            UpdateTabSizes();
            UiTheme.ApplyTypography(this);
            mainTabs.SelectedIndexChanged += delegate
            {
                if (mainTabs.SelectedTab == tabBatch && txtBatchFolder != null && txtBatchFolder.Text.Trim().Length == 0
                    && txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim()))
                {
                    txtBatchFolder.Text = txtFolder.Text.Trim();
                    lblBatchStatus.Text = "已沿用“重复文件删除”中的文件夹，点击“开始命名”即可读取标题并生成重命名列表。";
                }
                if (mainTabs.SelectedTab == tabModifyDoc && txtDocModifyFolder != null && txtDocModifyFolder.Text.Trim().Length == 0
                    && txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim()))
                {
                    txtDocModifyFolder.Text = txtFolder.Text.Trim();
                    lblDocModifyStatus.Text = "已沿用“重复文件删除”中的文件夹，点击“开始扫描”检测需要转换的文档。";
                }
                if (mainTabs.SelectedTab == tabImage && txtImageFolder != null && txtImageFolder.Text.Trim().Length == 0
                    && txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim()))
                {
                    txtImageFolder.Text = txtFolder.Text.Trim();
                    lblImageStatus.Text = "已沿用“重复文件删除”中的文件夹，点击“开始命名”即可读取图片日期并生成重命名列表。";
                }
                if (mainTabs.SelectedTab == tabAudio && txtAudioFolder != null && txtAudioFolder.Text.Trim().Length == 0
                    && txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim()))
                {
                    txtAudioFolder.Text = txtFolder.Text.Trim();
                    lblAudioStatus.Text = "已沿用“重复文件删除”中的文件夹，点击“开始命名”即可生成音频重命名列表。";
                }
                if (mainTabs.SelectedTab == tabEmpty && txtEmptyFolder != null && txtEmptyFolder.Text.Trim().Length == 0
                    && txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim()))
                {
                    txtEmptyFolder.Text = txtFolder.Text.Trim();
                    lblEmptyStatus.Text = "已沿用“重复文件删除”中的文件夹，点击“开始扫描”查找空白文件夹。";
                }
                mainTabs.Invalidate();
            };

            top.Resize += delegate { LayoutTop(); };
            bottom.Resize += delegate { LayoutBottom(); };
            LayoutTop();
            LayoutBottom();
            if (!string.IsNullOrEmpty(initialFolder) && Directory.Exists(initialFolder))
            {
                txtFolder.Text = initialFolder.TrimEnd('\\');
                UpdateButtonStates();
            }
            FormClosing += delegate(object s, FormClosingEventArgs e)
            {
                if (scanning)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在扫描，请等待扫描完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (batchBusy)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在批量处理文档，请等待完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (docModifyBusy)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在批量修改文档，请等待完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (imageBusy)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在批量处理图片，请等待完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (audioBusy)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在批量处理音频，请等待完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (emptyBusy)
                {
                    e.Cancel = true;
                    MessageBox.Show("正在扫描或清理空白文件夹，请等待完成后再关闭窗口。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };
        }

        /// <summary>
        /// 用独立的宽滚动条包裹表格：隐藏表格自带的细滚动条，改用可设置宽度的 VScrollBar / HScrollBar，方便鼠标拖动操作。
        /// </summary>
        private void WrapGrid(Panel page, DataGridView grid, out RoundedScrollBar vb, out RoundedScrollBar hb)
        {
            UiTheme.StyleGrid(grid);
            page.Padding = new Padding(1);
            page.BackColor = Color.FromArgb(218, 229, 242);

            Panel wrap = new Panel();
            wrap.Dock = DockStyle.Fill;
            wrap.BackColor = Color.White;

            grid.Dock = DockStyle.Fill;
            grid.ScrollBars = ScrollBars.None;

            vb = new RoundedScrollBar(false);
            vb.Dock = DockStyle.Right;
            vb.Width = 22;          // 加宽竖向滚动条
            vb.TabStop = false;

            hb = new RoundedScrollBar(true);
            hb.Dock = DockStyle.Bottom;
            hb.Height = 20;         // 加宽横向滚动条
            hb.TabStop = false;

            wrap.Controls.Add(grid);
            wrap.Controls.Add(vb);
            wrap.Controls.Add(hb);
            page.Controls.Add(wrap);

            RoundedScrollBar vbar = vb;
            RoundedScrollBar hbar = hb;
            DataGridView g = grid;

            vbar.Scroll += delegate
            {
                if (syncingScroll) return;
                syncingScroll = true;
                try
                {
                    if (g.RowCount > 0)
                    {
                        int idx = Math.Min(vbar.Value, g.RowCount - 1);
                        g.FirstDisplayedScrollingRowIndex = idx;
                    }
                }
                catch { }
                finally { syncingScroll = false; }
            };

            hbar.Scroll += delegate
            {
                if (syncingScroll) return;
                syncingScroll = true;
                try
                {
                    g.HorizontalScrollingOffset = Math.Max(0, hbar.Value);
                }
                catch { }
                finally { syncingScroll = false; }
            };

            g.Scroll += delegate { SyncScroll(g, vbar, hbar); };
            g.Resize += delegate { SyncScroll(g, vbar, hbar); };
        }

        private void SyncScroll(DataGridView grid, RoundedScrollBar vb, RoundedScrollBar hb)
        {
            if (syncingScroll) return;
            syncingScroll = true;
            try
            {
                int rc = grid.RowCount;
                int visible = 1;
                try { visible = Math.Max(1, grid.DisplayedRowCount(false)); } catch { }
                vb.Minimum = 0;
                vb.Maximum = Math.Max(0, rc - 1);
                vb.LargeChange = Math.Max(1, Math.Min(visible, Math.Max(1, rc)));
                vb.SmallChange = 1;
                vb.Enabled = rc > visible;

                int first = 0;
                try { first = grid.FirstDisplayedScrollingRowIndex; } catch { }
                if (first < 0) first = 0;
                int maxFirst = Math.Max(0, rc - visible);
                vb.Value = Math.Min(first, maxFirst);

                long totalW = 0;
                foreach (DataGridViewColumn col in grid.Columns)
                {
                    if (col.Visible) totalW += col.Width;
                }
                int clientW = Math.Max(1, grid.ClientSize.Width);
                long maxOffL = Math.Max(0, totalW - clientW);
                int maxOff = (int)Math.Min(int.MaxValue / 2, maxOffL);
                hb.Minimum = 0;
                hb.Maximum = Math.Max(0, (int)Math.Min(int.MaxValue / 2, totalW - 1));
                hb.LargeChange = Math.Max(1, clientW);
                hb.SmallChange = 30;
                hb.Enabled = maxOff > 0;
                int off = 0;
                try { off = grid.HorizontalScrollingOffset; } catch { }
                hb.Value = Math.Max(0, Math.Min(off, maxOff));
            }
            catch { }
            finally { syncingScroll = false; }
        }

        private DataGridView CreateFileGrid()
        {
            DataGridView g = new DataGridView();
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = true;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.AutoGenerateColumns = false;
            g.ColumnHeadersHeight = 34;
            g.RowTemplate.Height = 30;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            g.CellValueChanged += dgv_CellValueChanged;

            DataGridViewCheckBoxColumn colCheck = new DataGridViewCheckBoxColumn();
            colCheck.HeaderText = "选择";
            colCheck.Width = 50;
            colCheck.Name = "colCheck";
            g.Columns.Add(colCheck);

            DataGridViewTextBoxColumn colAction = new DataGridViewTextBoxColumn();
            colAction.HeaderText = "建议操作";
            colAction.Width = 86;
            colAction.Name = "colAction";
            colAction.ReadOnly = true;
            g.Columns.Add(colAction);

            DataGridViewTextBoxColumn colName = new DataGridViewTextBoxColumn();
            colName.HeaderText = "文件名";
            colName.Width = 250;
            colName.Name = "colName";
            colName.ReadOnly = true;
            g.Columns.Add(colName);

            DataGridViewTextBoxColumn colSize = new DataGridViewTextBoxColumn();
            colSize.HeaderText = "大小";
            colSize.Width = 90;
            colSize.Name = "colSize";
            colSize.ReadOnly = true;
            colSize.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            g.Columns.Add(colSize);

            DataGridViewTextBoxColumn colTime = new DataGridViewTextBoxColumn();
            colTime.HeaderText = "修改时间";
            colTime.Width = 145;
            colTime.Name = "colTime";
            colTime.ReadOnly = true;
            g.Columns.Add(colTime);

            DataGridViewTextBoxColumn colFolder = new DataGridViewTextBoxColumn();
            colFolder.HeaderText = "所在位置";
            colFolder.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colFolder.MinimumWidth = 200;
            colFolder.Name = "colFolder";
            colFolder.ReadOnly = true;
            g.Columns.Add(colFolder);

            DataGridViewTextBoxColumn colGroup = new DataGridViewTextBoxColumn();
            colGroup.HeaderText = "重复组";
            colGroup.Width = 70;
            colGroup.Name = "colGroup";
            colGroup.ReadOnly = true;
            colGroup.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colGroup);

            return g;
        }

        private DataGridView CreateFolderGrid()
        {
            DataGridView g = new DataGridView();
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = true;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.AutoGenerateColumns = false;
            g.ColumnHeadersHeight = 34;
            g.RowTemplate.Height = 30;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            g.CellValueChanged += dgvFolders_CellValueChanged;

            DataGridViewCheckBoxColumn colCheck = new DataGridViewCheckBoxColumn();
            colCheck.HeaderText = "选择";
            colCheck.Width = 50;
            colCheck.Name = "fcolCheck";
            g.Columns.Add(colCheck);

            DataGridViewTextBoxColumn colAction = new DataGridViewTextBoxColumn();
            colAction.HeaderText = "建议操作";
            colAction.Width = 86;
            colAction.Name = "fcolAction";
            colAction.ReadOnly = true;
            g.Columns.Add(colAction);

            DataGridViewTextBoxColumn colPath = new DataGridViewTextBoxColumn();
            colPath.HeaderText = "文件夹路径";
            colPath.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colPath.MinimumWidth = 260;
            colPath.Name = "fcolPath";
            colPath.ReadOnly = true;
            g.Columns.Add(colPath);

            DataGridViewTextBoxColumn colCount = new DataGridViewTextBoxColumn();
            colCount.HeaderText = "文件数";
            colCount.Width = 70;
            colCount.Name = "fcolCount";
            colCount.ReadOnly = true;
            colCount.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colCount);

            DataGridViewTextBoxColumn colSize = new DataGridViewTextBoxColumn();
            colSize.HeaderText = "文件夹大小";
            colSize.Width = 100;
            colSize.Name = "fcolSize";
            colSize.ReadOnly = true;
            colSize.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            g.Columns.Add(colSize);

            DataGridViewTextBoxColumn colTime = new DataGridViewTextBoxColumn();
            colTime.HeaderText = "修改时间";
            colTime.Width = 150;
            colTime.Name = "fcolTime";
            colTime.ReadOnly = true;
            g.Columns.Add(colTime);

            return g;
        }

        /// <summary>平均分配顶部标签宽度，充分利用标题栏下方空间。</summary>
        private void UpdateTabSizes()
        {
            if (mainTabs == null || mainTabs.TabPages.Count == 0) return;
            int count = mainTabs.TabPages.Count;
            int avail = Math.Max(100, mainTabs.ClientSize.Width - 64);
            int w = Math.Max(132, Math.Min(230, avail / count));
            if (mainTabs.ItemSize.Width != w || mainTabs.ItemSize.Height != 44)
                mainTabs.ItemSize = new Size(w, 44);
        }

        /// <summary>自绘顶部标签：现代分段式导航，选中项蓝底白字。</summary>
        private void mainTabs_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (mainTabs == null || e.Index < 0 || e.Index >= mainTabs.TabPages.Count) return;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Rectangle b = e.Bounds;
            using (SolidBrush headerBg = new SolidBrush(Color.White))
                g.FillRectangle(headerBg, b);
            bool selected = e.Index == mainTabs.SelectedIndex;
            bool hot = (e.State & DrawItemState.HotLight) != 0;
            Rectangle r = new Rectangle(b.X + 5, b.Y + 7, Math.Max(10, b.Width - 10), Math.Max(10, b.Height - 14));

            if (selected)
            {
                using (GraphicsPath path = RoundedButton.RoundRectPath(r, 8))
                using (SolidBrush fill = new SolidBrush(UiPalette.Primary))
                    g.FillPath(fill, path);
            }
            else if (hot)
            {
                using (GraphicsPath path = RoundedButton.RoundRectPath(r, 8))
                using (SolidBrush fill = new SolidBrush(UiPalette.PrimaryHover))
                    g.FillPath(fill, path);
            }

            using (Font f = new Font(mainTabs.Font, selected ? FontStyle.Bold : FontStyle.Regular))
            {
                TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix;
                TextRenderer.DrawText(g, mainTabs.TabPages[e.Index].Text, f, r,
                    selected ? Color.White : Color.FromArgb(74, 96, 120), flags);
            }
        }
        /// <summary>构建“批量重命名文档”标签页（整体布局与“重复文件删除”页统一）。</summary>
        private void BuildBatchPage()
        {
            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = UiPalette.Bg;

            // ============ 顶部操作区 ============
            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lbl = new Label();
            lbl.Text = "文档文件夹：";
            lbl.AutoSize = true;
            lbl.Location = new Point(12, 16);
            top.Controls.Add(lbl);

            txtBatchFolder = new DashedTextBox();
            txtBatchFolder.ReadOnly = true;
                        txtBatchFolder.Location = new Point(108, 10);
            txtBatchFolder.Size = new Size(600, 28);
            top.Controls.Add(txtBatchFolder);

            btnBatchPick = new RoundedButton();
            btnBatchPick.Text = "选择文件夹…";
            btnBatchPick.Size = new Size(126, 31);
            btnBatchPick.Click += btnBatchPick_Click;
            top.Controls.Add(btnBatchPick);

            btnBatchRename = new RoundedButton();
            btnBatchRename.Text = "开始命名";
            btnBatchRename.Size = new Size(126, 34);
            btnBatchRename.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnBatchRename.ForeColor = Color.White;
            btnBatchRename.BackColor = Color.FromArgb(0, 120, 212);
            btnBatchRename.FlatStyle = FlatStyle.Flat;
            btnBatchRename.FlatAppearance.BorderSize = 0;
            btnBatchRename.Click += btnBatchRename_Click;
            top.Controls.Add(btnBatchRename);

            btnBatchCancel = new RoundedButton();
            btnBatchCancel.Text = "终止操作";
            btnBatchCancel.Size = new Size(110, 34);
            btnBatchCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnBatchCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnBatchCancel.BackColor = UiPalette.Surface;
            btnBatchCancel.FlatStyle = FlatStyle.Flat;
            btnBatchCancel.FlatAppearance.BorderSize = 1;
            btnBatchCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnBatchCancel.Click += delegate(object s, EventArgs e) { btnCancel_Click(s, e); };
            top.Controls.Add(btnBatchCancel);

            lblBatchOpt = new Label();
            lblBatchOpt.Text = "重命名选项（可多选）：";
            lblBatchOpt.AutoSize = true;
            lblBatchOpt.ForeColor = Color.FromArgb(60, 70, 86);
            top.Controls.Add(lblBatchOpt);

            chkDocPrefix = new ModernCheckBox();
            chkDocPrefix.Text = "前缀";
            chkDocPrefix.AutoSize = true;
            chkDocPrefix.Checked = false;
            chkDocPrefix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkDocPrefix);

            txtDocPrefix = new DashedTextBox();
            txtDocPrefix.Width = 88;
            txtDocPrefix.MaxLength = 40;
            txtDocPrefix.Enabled = false;
            top.Controls.Add(txtDocPrefix);

            chkDocSuffix = new ModernCheckBox();
            chkDocSuffix.Text = "后缀";
            chkDocSuffix.AutoSize = true;
            chkDocSuffix.Checked = false;
            chkDocSuffix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkDocSuffix);

            txtDocSuffix = new DashedTextBox();
            txtDocSuffix.Width = 88;
            txtDocSuffix.MaxLength = 40;
            txtDocSuffix.Enabled = false;
            top.Controls.Add(txtDocSuffix);

            chkDocUseDate = new ModernCheckBox();
            chkDocUseDate.Text = "日期";
            chkDocUseDate.AutoSize = true;
            chkDocUseDate.Checked = false;
            top.Controls.Add(chkDocUseDate);

            chkDocFolder = new ModernCheckBox();
            chkDocFolder.Text = "文件夹";
            chkDocFolder.AutoSize = true;
            chkDocFolder.Checked = false;
            top.Controls.Add(chkDocFolder);

            chkDocNumber = new ModernCheckBox();
            chkDocNumber.Text = "数字";
            chkDocNumber.AutoSize = true;
            chkDocNumber.Checked = false;
            top.Controls.Add(chkDocNumber);

            // ============ 文件列表区（与重复文件删除页列表同尺寸） ============
            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;
            dgvBatchPreview = CreatePreviewGrid(false);
            WrapGrid(listHost, dgvBatchPreview, out vScrollBatchPreview, out hScrollBatchPreview);

            // ============ 底部状态与操作区 ============
            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblBatchStatus = new Label();
            lblBatchStatus.Text = "请选择文档文件夹，然后点击“开始命名”。";
            lblBatchStatus.AutoSize = false;
            lblBatchStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblBatchStatus.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(lblBatchStatus);

            btnBatchRescan = new RoundedButton();
            btnBatchRescan.Text = "重新扫描";
            btnBatchRescan.Size = new Size(110, 38);
            btnBatchRescan.Click += delegate(object s, EventArgs e) { btnBatchRename_Click(s, e); };
            bottom.Controls.Add(btnBatchRescan);
            btnBatchRescan.BringToFront();

            btnBatchDiscard = new RoundedButton();
            btnBatchDiscard.Text = "取消";
            btnBatchDiscard.Size = new Size(92, 38);
            btnBatchDiscard.Click += btnBatchDiscard_Click;
            bottom.Controls.Add(btnBatchDiscard);
            btnBatchDiscard.BringToFront();

            btnBatchConfirm = new RoundedButton();
            btnBatchConfirm.Text = "确认重命名";
            btnBatchConfirm.Size = new Size(130, 38);
            btnBatchConfirm.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnBatchConfirm.ForeColor = Color.White;
            btnBatchConfirm.BackColor = Color.FromArgb(0, 120, 212);
            btnBatchConfirm.FlatStyle = FlatStyle.Flat;
            btnBatchConfirm.FlatAppearance.BorderSize = 0;
            btnBatchConfirm.Click += btnBatchConfirm_Click;
            bottom.Controls.Add(btnBatchConfirm);
            btnBatchConfirm.BringToFront();
            lblBatchStatus.SendToBack();

            // ============ 进度条区（位于文件列表下方） ============
            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            batchProgress = new DashedProgressBar();
            batchProgress.Minimum = 0;
            batchProgress.Maximum = 100;
            batchProgress.Value = 0;
            batchProgress.Location = new Point(12, 5);
            batchProgress.Size = new Size(1136, 16);
            batchProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(batchProgress);
            progressPanel.Resize += delegate
            {
                batchProgress.Location = new Point(12, 5);
                batchProgress.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            page.Controls.Add(listHost);
            page.Controls.Add(top);
            page.Controls.Add(progressPanel);
            page.Controls.Add(bottom);
            page.Resize += delegate { LayoutBatchPage(page); };
            top.Resize += delegate { LayoutBatchPage(page); };
            bottom.Resize += delegate { LayoutBatchPage(page); };
            tabBatch.Controls.Add(page);
            LayoutBatchPage(page);

            ToolTip batchTip = new ToolTip();
            batchTip.SetToolTip(btnBatchPick, "选择需要批量重命名的文档所在文件夹");
            batchTip.SetToolTip(btnBatchRename, "读取文档内部标题，在下方列表生成重命名预览");
            batchTip.SetToolTip(btnBatchCancel, "终止正在进行的批量重命名操作");
            batchTip.SetToolTip(btnBatchRescan, "用当前文档文件夹重新扫描并生成重命名列表");
            batchTip.SetToolTip(btnBatchDiscard, "取消当前重命名预览并恢复本页初始状态");
            batchTip.SetToolTip(btnBatchConfirm, "按列表中所勾选的文档执行重命名");
            batchTip.SetToolTip(chkDocPrefix, "在文档标题前增加自定义前缀（填写在右侧输入框）");
            batchTip.SetToolTip(txtDocPrefix, "输入要添加的前缀文字");
            batchTip.SetToolTip(chkDocSuffix, "在文档标题后增加自定义后缀（填写在右侧输入框）");
            batchTip.SetToolTip(txtDocSuffix, "输入要添加的后缀文字");
            batchTip.SetToolTip(chkDocUseDate, "使用文档文件修改日期（yyyyMMdd）");
            batchTip.SetToolTip(chkDocFolder, "在文件名中加入文档所在文件夹的名称");
            batchTip.SetToolTip(chkDocNumber, "在每个文件夹内按 -001、-002、-003… 依次追加四位数字");
        }

        private void LayoutBatchPage(Panel page)
        {
            if (page == null || txtBatchFolder == null || btnBatchPick == null) return;
            int w = page.ClientSize.Width;
            int right = Math.Max(240, w - 12);
            btnBatchPick.Location = new Point(right - btnBatchPick.Width, 8);
            txtBatchFolder.Location = new Point(108, 10);
            txtBatchFolder.Size = new Size(Math.Max(120, btnBatchPick.Left - 108 - 10), 28);

            btnBatchCancel.Location = new Point(right - btnBatchCancel.Width, 52);
            btnBatchRename.Location = new Point(btnBatchCancel.Left - 10 - btnBatchRename.Width, 52);

            // 第二行整体布局：功能按钮靠右，重命名多选项和前缀/后缀输入框放在按钮左侧
            if (chkDocNumber != null)
            {
                int x = btnBatchRename.Left - 24;
                chkDocNumber.Location = new Point(x - chkDocNumber.Width, 59);
                x = chkDocNumber.Left - 18;
                chkDocFolder.Location = new Point(x - chkDocFolder.Width, 59);
                x = chkDocFolder.Left - 18;
                chkDocUseDate.Location = new Point(x - chkDocUseDate.Width, 59);
                x = chkDocUseDate.Left - 18;
                txtDocSuffix.Location = new Point(x - txtDocSuffix.Width, 54);
                x = txtDocSuffix.Left - 5;
                chkDocSuffix.Location = new Point(x - chkDocSuffix.Width, 59);
                x = chkDocSuffix.Left - 18;
                txtDocPrefix.Location = new Point(x - txtDocPrefix.Width, 54);
                x = txtDocPrefix.Left - 5;
                chkDocPrefix.Location = new Point(x - chkDocPrefix.Width, 59);
                x = chkDocPrefix.Left - 12;
                if (lblBatchOpt != null) lblBatchOpt.Location = new Point(x - lblBatchOpt.Width, 60);
            }

            if (btnBatchConfirm != null && btnBatchConfirm.Parent != null)
            {
                Panel bb = (Panel)btnBatchConfirm.Parent;
                int bx = bb.ClientSize.Width - 12;
                btnBatchConfirm.Location = new Point(Math.Max(220, bx - btnBatchConfirm.Width), 14);
                bx = btnBatchConfirm.Left - 10;
                if (btnBatchDiscard != null) btnBatchDiscard.Location = new Point(Math.Max(120, bx - btnBatchDiscard.Width), 14);
                if (btnBatchDiscard != null) bx = btnBatchDiscard.Left - 10;
                if (btnBatchRescan != null) btnBatchRescan.Location = new Point(Math.Max(20, bx - btnBatchRescan.Width), 14);
            }
            if (lblBatchStatus != null && btnBatchRescan != null)
            {
                lblBatchStatus.Location = new Point(12, 21);
                lblBatchStatus.Size = new Size(Math.Max(120, btnBatchRescan.Left - 24), 24);
            }
        }

        /// <summary>创建批量重命名预览列表，表格样式与重复文件列表保持一致。</summary>
        private DataGridView CreatePreviewGrid(bool forImage, bool forAudio = false)
        {
            bool compact = forImage || forAudio;
            DataGridView g = new DataGridView();
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = true;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.AutoGenerateColumns = false;
            g.ColumnHeadersHeight = 34;
            g.RowTemplate.Height = 30;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            g.CurrentCellDirtyStateChanged += delegate
            {
                try { if (g.IsCurrentCellDirty) g.CommitEdit(DataGridViewDataErrorContexts.Commit); }
                catch { }
            };

            DataGridViewCheckBoxColumn colCheck = new DataGridViewCheckBoxColumn();
            colCheck.HeaderText = "选择";
            colCheck.Width = 50;
            colCheck.Name = "pcolCheck";
            colCheck.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colCheck);

            DataGridViewTextBoxColumn colOld = new DataGridViewTextBoxColumn();
            colOld.HeaderText = "原文件名";
            colOld.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colOld.FillWeight = compact ? 32 : 42;
            colOld.MinimumWidth = compact ? 190 : 220;
            colOld.Name = "pcolOld";
            colOld.ReadOnly = true;
            g.Columns.Add(colOld);

            DataGridViewTextBoxColumn colNew = new DataGridViewTextBoxColumn();
            colNew.HeaderText = compact ? "新文件名（前缀_日期_文件夹名_后缀_数字 + 原后缀）" : "新文件名（标题 + 附加选项 + 原后缀）";
            colNew.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colNew.FillWeight = compact ? 42 : 58;
            colNew.MinimumWidth = compact ? 240 : 260;
            colNew.Name = "pcolNew";
            colNew.ReadOnly = true;
            colNew.DefaultCellStyle.ForeColor = Color.FromArgb(0, 110, 200);
            g.Columns.Add(colNew);

            if (compact)
            {
                DataGridViewTextBoxColumn colDate = new DataGridViewTextBoxColumn();
                colDate.HeaderText = forImage ? "图片日期" : "音频日期";
                colDate.Width = 150;
                colDate.Name = "pcolDate";
                colDate.ReadOnly = true;
                g.Columns.Add(colDate);
            }

            DataGridViewTextBoxColumn colNote = new DataGridViewTextBoxColumn();
            colNote.HeaderText = "说明";
            colNote.Width = compact ? 220 : 200;
            colNote.Name = "pcolNote";
            colNote.ReadOnly = true;
            g.Columns.Add(colNote);

            return g;
        }

        private void PopulateBatchPreview(BatchPlan plan)
        {
            currentBatchPlan = plan;
            if (dgvBatchPreview == null || plan == null) return;
            dgvBatchPreview.SuspendLayout();
            dgvBatchPreview.Rows.Clear();
            foreach (DocRenameItem item in plan.Items)
            {
                int idx = dgvBatchPreview.Rows.Add();
                DataGridViewRow row = dgvBatchPreview.Rows[idx];
                row.Tag = item;
                row.Cells[0].Value = item.DefaultSelected;
                row.Cells[1].Value = item.OldName;
                row.Cells[2].Value = item.CanRename ? item.NewName : "—";
                row.Cells[3].Value = item.Note ?? "";
                if (!item.CanRename)
                {
                    row.Cells[0].ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 155, 165);
                    row.DefaultCellStyle.BackColor = Color.FromArgb(246, 247, 249);
                }
            }
            dgvBatchPreview.ResumeLayout();
            dgvBatchPreview.ClearSelection();
            try
            {
                if (vScrollBatchPreview != null && hScrollBatchPreview != null)
                    SyncScroll(dgvBatchPreview, vScrollBatchPreview, hScrollBatchPreview);
                if (dgvBatchPreview.Rows.Count > 0) dgvBatchPreview.FirstDisplayedScrollingRowIndex = 0;
            }
            catch { }
        }

        private void PopulateImagePreview(ImageBatchPlan plan)
        {
            currentImagePlan = plan;
            if (dgvImagePreview == null || plan == null) return;
            DataGridViewColumn newCol = dgvImagePreview.Columns["pcolNew"];
            if (newCol != null) newCol.HeaderText = "新文件名（" + plan.GetPatternShortText() + " + 原后缀）";
            dgvImagePreview.SuspendLayout();
            dgvImagePreview.Rows.Clear();
            foreach (ImageRenameItem item in plan.Items)
            {
                int idx = dgvImagePreview.Rows.Add();
                DataGridViewRow row = dgvImagePreview.Rows[idx];
                row.Tag = item;
                row.Cells[0].Value = item.CanRename;
                row.Cells[1].Value = item.OldName;
                row.Cells[2].Value = item.CanRename ? item.NewName : "—";
                row.Cells[3].Value = item.TakenDate == DateTime.MinValue ? "—" : item.TakenDate.ToString("yyyy-MM-dd HH:mm:ss");
                row.Cells[4].Value = item.Note ?? "";
                if (!item.CanRename)
                {
                    row.Cells[0].ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 155, 165);
                    row.DefaultCellStyle.BackColor = Color.FromArgb(246, 247, 249);
                }
            }
            dgvImagePreview.ResumeLayout();
            dgvImagePreview.ClearSelection();
            try
            {
                if (vScrollImagePreview != null && hScrollImagePreview != null)
                    SyncScroll(dgvImagePreview, vScrollImagePreview, hScrollImagePreview);
                if (dgvImagePreview.Rows.Count > 0) dgvImagePreview.FirstDisplayedScrollingRowIndex = 0;
            }
            catch { }
        }

        private void ClearBatchPreview()
        {
            currentBatchPlan = null;
            if (dgvBatchPreview != null)
            {
                dgvBatchPreview.Rows.Clear();
                try
                {
                    if (vScrollBatchPreview != null && hScrollBatchPreview != null)
                        SyncScroll(dgvBatchPreview, vScrollBatchPreview, hScrollBatchPreview);
                }
                catch { }
            }
        }

        private void ClearImagePreview()
        {
            currentImagePlan = null;
            if (dgvImagePreview != null)
            {
                dgvImagePreview.Rows.Clear();
                try
                {
                    if (vScrollImagePreview != null && hScrollImagePreview != null)
                        SyncScroll(dgvImagePreview, vScrollImagePreview, hScrollImagePreview);
                }
                catch { }
            }
        }

        private List<DocRenameItem> GetSelectedBatchItems()
        {
            List<DocRenameItem> list = new List<DocRenameItem>();
            if (dgvBatchPreview == null) return list;
            dgvBatchPreview.EndEdit();
            foreach (DataGridViewRow row in dgvBatchPreview.Rows)
            {
                DocRenameItem item = row.Tag as DocRenameItem;
                if (item == null || !item.CanRename) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) list.Add(item);
            }
            return list;
        }

        private List<ImageRenameItem> GetSelectedImageItems()
        {
            List<ImageRenameItem> list = new List<ImageRenameItem>();
            if (dgvImagePreview == null) return list;
            dgvImagePreview.EndEdit();
            foreach (DataGridViewRow row in dgvImagePreview.Rows)
            {
                ImageRenameItem item = row.Tag as ImageRenameItem;
                if (item == null || !item.CanRename) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) list.Add(item);
            }
            return list;
        }

        private void PopulateAudioPreview(AudioBatchPlan plan)
        {
            currentAudioPlan = plan;
            if (dgvAudioPreview == null || plan == null) return;
            DataGridViewColumn newCol = dgvAudioPreview.Columns["pcolNew"];
            if (newCol != null) newCol.HeaderText = "新文件名（" + plan.GetPatternShortText() + " + 原后缀）";
            dgvAudioPreview.SuspendLayout();
            dgvAudioPreview.Rows.Clear();
            foreach (AudioRenameItem item in plan.Items)
            {
                int idx = dgvAudioPreview.Rows.Add();
                DataGridViewRow row = dgvAudioPreview.Rows[idx];
                row.Tag = item;
                row.Cells[0].Value = item.CanRename;
                row.Cells[1].Value = item.OldName;
                row.Cells[2].Value = item.CanRename ? item.NewName : "—";
                row.Cells[3].Value = item.TakenDate == DateTime.MinValue ? "—" : item.TakenDate.ToString("yyyy-MM-dd HH:mm:ss");
                row.Cells[4].Value = item.Note ?? "";
                if (!item.CanRename)
                {
                    row.Cells[0].ReadOnly = true;
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 155, 165);
                    row.DefaultCellStyle.BackColor = Color.FromArgb(246, 247, 249);
                }
            }
            dgvAudioPreview.ResumeLayout();
            dgvAudioPreview.ClearSelection();
            try
            {
                if (vScrollAudioPreview != null && hScrollAudioPreview != null)
                    SyncScroll(dgvAudioPreview, vScrollAudioPreview, hScrollAudioPreview);
                if (dgvAudioPreview.Rows.Count > 0) dgvAudioPreview.FirstDisplayedScrollingRowIndex = 0;
            }
            catch { }
        }

        private void ClearAudioPreview()
        {
            currentAudioPlan = null;
            if (dgvAudioPreview != null)
            {
                dgvAudioPreview.Rows.Clear();
                try
                {
                    if (vScrollAudioPreview != null && hScrollAudioPreview != null)
                        SyncScroll(dgvAudioPreview, vScrollAudioPreview, hScrollAudioPreview);
                }
                catch { }
            }
        }

        private List<AudioRenameItem> GetSelectedAudioItems()
        {
            List<AudioRenameItem> list = new List<AudioRenameItem>();
            if (dgvAudioPreview == null) return list;
            dgvAudioPreview.EndEdit();
            foreach (DataGridViewRow row in dgvAudioPreview.Rows)
            {
                AudioRenameItem item = row.Tag as AudioRenameItem;
                if (item == null || !item.CanRename) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) list.Add(item);
            }
            return list;
        }

        private bool TryPickBatchFolder(out string folder)
        {
            folder = "";
            string start = txtBatchFolder != null ? txtBatchFolder.Text.Trim() : "";
            if (start.Length == 0 || !Directory.Exists(start)) start = txtFolder != null ? txtFolder.Text.Trim() : "";
            using (FolderPickerForm picker = new FolderPickerForm(start))
            {
                if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedPath.Length == 0) return false;
                folder = picker.SelectedPath;
                return true;
            }
        }

        private void btnBatchPick_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            string folder;
            if (!TryPickBatchFolder(out folder)) return;
            txtBatchFolder.Text = folder;
            ClearBatchPreview();
            batchProgress.Value = 0;
            lblBatchStatus.Text = "已选择文件夹，点击“开始命名”读取文档标题并生成重命名列表。";
            UpdateButtonStates();
        }

        /// <summary>构建“批量重命名图片”标签页（整体布局与“重复文件删除”页统一）。</summary>
        private void BuildImagePage()
        {
            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = UiPalette.Bg;

            // ============ 顶部操作区 ============
            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lbl = new Label();
            lbl.Text = "图片文件夹：";
            lbl.AutoSize = true;
            lbl.Location = new Point(12, 16);
            top.Controls.Add(lbl);

            txtImageFolder = new DashedTextBox();
            txtImageFolder.ReadOnly = true;
                        txtImageFolder.Location = new Point(108, 10);
            txtImageFolder.Size = new Size(600, 28);
            top.Controls.Add(txtImageFolder);

            btnImagePick = new RoundedButton();
            btnImagePick.Text = "选择文件夹…";
            btnImagePick.Size = new Size(126, 31);
            btnImagePick.Click += btnImagePick_Click;
            top.Controls.Add(btnImagePick);

            btnImageRename = new RoundedButton();
            btnImageRename.Text = "开始命名";
            btnImageRename.Size = new Size(126, 34);
            btnImageRename.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnImageRename.ForeColor = Color.White;
            btnImageRename.BackColor = Color.FromArgb(0, 120, 212);
            btnImageRename.FlatStyle = FlatStyle.Flat;
            btnImageRename.FlatAppearance.BorderSize = 0;
            btnImageRename.Click += btnImageRename_Click;
            top.Controls.Add(btnImageRename);

            btnImageCancel = new RoundedButton();
            btnImageCancel.Text = "终止操作";
            btnImageCancel.Size = new Size(110, 34);
            btnImageCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnImageCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnImageCancel.BackColor = UiPalette.Surface;
            btnImageCancel.FlatStyle = FlatStyle.Flat;
            btnImageCancel.FlatAppearance.BorderSize = 1;
            btnImageCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnImageCancel.Click += delegate(object s, EventArgs e) { btnCancel_Click(s, e); };
            top.Controls.Add(btnImageCancel);

            lblImageOpt = new Label();
            lblImageOpt.Text = "重命名选项（可多选）：";
            lblImageOpt.AutoSize = true;
            lblImageOpt.ForeColor = Color.FromArgb(60, 70, 86);
            top.Controls.Add(lblImageOpt);

            chkImgUseDate = new ModernCheckBox();
            chkImgUseDate.Text = "日期";
            chkImgUseDate.AutoSize = true;
            chkImgUseDate.Checked = true;
            top.Controls.Add(chkImgUseDate);

            chkImgUseFolder = new ModernCheckBox();
            chkImgUseFolder.Text = "文件夹";
            chkImgUseFolder.AutoSize = true;
            chkImgUseFolder.Checked = false;
            top.Controls.Add(chkImgUseFolder);

            chkImgUseNumber = new ModernCheckBox();
            chkImgUseNumber.Text = "数字";
            chkImgUseNumber.AutoSize = true;
            chkImgUseNumber.Checked = true;
            top.Controls.Add(chkImgUseNumber);

            chkImgPrefix = new ModernCheckBox();
            chkImgPrefix.Text = "前缀";
            chkImgPrefix.AutoSize = true;
            chkImgPrefix.Checked = false;
            chkImgPrefix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkImgPrefix);

            txtImgPrefix = new DashedTextBox();
            txtImgPrefix.Width = 72;
            txtImgPrefix.MaxLength = 40;
            txtImgPrefix.Enabled = false;
            top.Controls.Add(txtImgPrefix);

            chkImgSuffix = new ModernCheckBox();
            chkImgSuffix.Text = "后缀";
            chkImgSuffix.AutoSize = true;
            chkImgSuffix.Checked = false;
            chkImgSuffix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkImgSuffix);

            txtImgSuffix = new DashedTextBox();
            txtImgSuffix.Width = 72;
            txtImgSuffix.MaxLength = 40;
            txtImgSuffix.Enabled = false;
            top.Controls.Add(txtImgSuffix);

            // ============ 文件列表区（与重复文件删除页列表同尺寸） ============
            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;
            dgvImagePreview = CreatePreviewGrid(true);
            WrapGrid(listHost, dgvImagePreview, out vScrollImagePreview, out hScrollImagePreview);

            // ============ 底部状态与操作区 ============
            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblImageStatus = new Label();
            lblImageStatus.Text = "请选择图片文件夹，然后点击“开始命名”。";
            lblImageStatus.AutoSize = false;
            lblImageStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblImageStatus.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(lblImageStatus);

            btnImageRescan = new RoundedButton();
            btnImageRescan.Text = "重新扫描";
            btnImageRescan.Size = new Size(110, 38);
            btnImageRescan.Click += delegate(object s, EventArgs e) { btnImageRename_Click(s, e); };
            bottom.Controls.Add(btnImageRescan);
            btnImageRescan.BringToFront();

            btnImageDiscard = new RoundedButton();
            btnImageDiscard.Text = "取消";
            btnImageDiscard.Size = new Size(92, 38);
            btnImageDiscard.Click += btnImageDiscard_Click;
            bottom.Controls.Add(btnImageDiscard);
            btnImageDiscard.BringToFront();

            btnImageConfirm = new RoundedButton();
            btnImageConfirm.Text = "确认重命名";
            btnImageConfirm.Size = new Size(130, 38);
            btnImageConfirm.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnImageConfirm.ForeColor = Color.White;
            btnImageConfirm.BackColor = Color.FromArgb(0, 120, 212);
            btnImageConfirm.FlatStyle = FlatStyle.Flat;
            btnImageConfirm.FlatAppearance.BorderSize = 0;
            btnImageConfirm.Click += btnImageConfirm_Click;
            bottom.Controls.Add(btnImageConfirm);
            btnImageConfirm.BringToFront();
            lblImageStatus.SendToBack();

            // ============ 进度条区（位于文件列表下方） ============
            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            imageProgress = new DashedProgressBar();
            imageProgress.Minimum = 0;
            imageProgress.Maximum = 100;
            imageProgress.Value = 0;
            imageProgress.Location = new Point(12, 5);
            imageProgress.Size = new Size(1136, 16);
            imageProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(imageProgress);
            progressPanel.Resize += delegate
            {
                imageProgress.Location = new Point(12, 5);
                imageProgress.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            page.Controls.Add(listHost);
            page.Controls.Add(top);
            page.Controls.Add(progressPanel);
            page.Controls.Add(bottom);
            page.Resize += delegate { LayoutImagePage(page); };
            top.Resize += delegate { LayoutImagePage(page); };
            bottom.Resize += delegate { LayoutImagePage(page); };
            tabImage.Controls.Add(page);
            LayoutImagePage(page);

            ToolTip imageTip = new ToolTip();
            imageTip.SetToolTip(btnImagePick, "选择需要批量重命名的图片所在文件夹");
            imageTip.SetToolTip(btnImageRename, "按所选重命名选项在下方列表生成重命名预览");
            imageTip.SetToolTip(btnImageCancel, "终止正在进行的批量重命名操作");
            imageTip.SetToolTip(btnImageRescan, "用当前图片文件夹重新扫描并生成重命名列表");
            imageTip.SetToolTip(btnImageDiscard, "取消当前重命名预览并恢复本页初始状态");
            imageTip.SetToolTip(btnImageConfirm, "按列表中所勾选的图片执行重命名");
            imageTip.SetToolTip(chkImgUseDate, "使用图片拍摄日期（yyyyMMdd；优先 EXIF，缺失时用文件修改日期）");
            imageTip.SetToolTip(chkImgUseFolder, "使用图片所在文件夹的名称");
            imageTip.SetToolTip(chkImgUseNumber, "在文件名末尾追加 -001、-002、-003… 四位数字并自动去重");
            imageTip.SetToolTip(chkImgPrefix, "在图片文件名前增加自定义前缀（填写在右侧输入框）");
            imageTip.SetToolTip(txtImgPrefix, "输入要添加的前缀文字");
            imageTip.SetToolTip(chkImgSuffix, "在图片文件名中增加自定义后缀（填写在右侧输入框）");
            imageTip.SetToolTip(txtImgSuffix, "输入要添加的后缀文字");
        }

        private void LayoutImagePage(Panel page)
        {
            if (page == null || txtImageFolder == null || btnImagePick == null) return;
            int w = page.ClientSize.Width;
            int right = Math.Max(240, w - 12);
            btnImagePick.Location = new Point(right - btnImagePick.Width, 8);
            txtImageFolder.Location = new Point(108, 10);
            txtImageFolder.Size = new Size(Math.Max(120, btnImagePick.Left - 108 - 10), 28);

            // 第二行整体布局：功能按钮靠右，重命名多选项放在按钮左侧
            if (chkImgUseNumber != null)
            {
                btnImageCancel.Location = new Point(right - btnImageCancel.Width, 52);
                btnImageRename.Location = new Point(btnImageCancel.Left - 10 - btnImageRename.Width, 52);
                int x = btnImageRename.Left - 24;
                chkImgUseNumber.Location = new Point(x - chkImgUseNumber.Width, 59);
                x = chkImgUseNumber.Left - 18;
                chkImgUseFolder.Location = new Point(x - chkImgUseFolder.Width, 59);
                x = chkImgUseFolder.Left - 18;
                chkImgUseDate.Location = new Point(x - chkImgUseDate.Width, 59);
                x = chkImgUseDate.Left - 18;
                txtImgSuffix.Location = new Point(x - txtImgSuffix.Width, 54);
                x = txtImgSuffix.Left - 5;
                chkImgSuffix.Location = new Point(x - chkImgSuffix.Width, 59);
                x = chkImgSuffix.Left - 14;
                txtImgPrefix.Location = new Point(x - txtImgPrefix.Width, 54);
                x = txtImgPrefix.Left - 5;
                chkImgPrefix.Location = new Point(x - chkImgPrefix.Width, 59);
                x = chkImgPrefix.Left - 12;
                if (lblImageOpt != null)
                {
                    lblImageOpt.Location = new Point(x - lblImageOpt.Width, 60);
                }
            }

            if (btnImageConfirm != null && btnImageConfirm.Parent != null)
            {
                Panel ib = (Panel)btnImageConfirm.Parent;
                int ix = ib.ClientSize.Width - 12;
                btnImageConfirm.Location = new Point(Math.Max(220, ix - btnImageConfirm.Width), 14);
                ix = btnImageConfirm.Left - 10;
                if (btnImageDiscard != null) btnImageDiscard.Location = new Point(Math.Max(120, ix - btnImageDiscard.Width), 14);
                if (btnImageDiscard != null) ix = btnImageDiscard.Left - 10;
                if (btnImageRescan != null) btnImageRescan.Location = new Point(Math.Max(20, ix - btnImageRescan.Width), 14);
            }
            if (lblImageStatus != null && btnImageRescan != null)
            {
                lblImageStatus.Location = new Point(12, 21);
                lblImageStatus.Size = new Size(Math.Max(120, btnImageRescan.Left - 24), 24);
            }
        }

        /// <summary>构建“批量重命名音频”标签页，界面和命名选项与批量重命名图片保持一致。</summary>
        private void BuildAudioPage()
        {
            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = UiPalette.Bg;

            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lbl = new Label();
            lbl.Text = "音频文件夹：";
            lbl.AutoSize = true;
            lbl.Location = new Point(12, 16);
            top.Controls.Add(lbl);

            txtAudioFolder = new DashedTextBox();
            txtAudioFolder.ReadOnly = true;
                        txtAudioFolder.Location = new Point(108, 10);
            txtAudioFolder.Size = new Size(600, 28);
            top.Controls.Add(txtAudioFolder);

            btnAudioPick = new RoundedButton();
            btnAudioPick.Text = "选择文件夹…";
            btnAudioPick.Size = new Size(126, 31);
            btnAudioPick.Click += btnAudioPick_Click;
            top.Controls.Add(btnAudioPick);

            btnAudioRename = new RoundedButton();
            btnAudioRename.Text = "开始命名";
            btnAudioRename.Size = new Size(126, 34);
            btnAudioRename.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnAudioRename.ForeColor = Color.White;
            btnAudioRename.BackColor = Color.FromArgb(0, 120, 212);
            btnAudioRename.FlatStyle = FlatStyle.Flat;
            btnAudioRename.FlatAppearance.BorderSize = 0;
            btnAudioRename.Click += btnAudioRename_Click;
            top.Controls.Add(btnAudioRename);

            btnAudioCancel = new RoundedButton();
            btnAudioCancel.Text = "终止操作";
            btnAudioCancel.Size = new Size(110, 34);
            btnAudioCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnAudioCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnAudioCancel.BackColor = UiPalette.Surface;
            btnAudioCancel.FlatStyle = FlatStyle.Flat;
            btnAudioCancel.FlatAppearance.BorderSize = 1;
            btnAudioCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnAudioCancel.Click += delegate(object s, EventArgs e) { btnCancel_Click(s, e); };
            top.Controls.Add(btnAudioCancel);

            lblAudioOpt = new Label();
            lblAudioOpt.Text = "重命名选项（可多选）：";
            lblAudioOpt.AutoSize = true;
            lblAudioOpt.ForeColor = Color.FromArgb(60, 70, 86);
            top.Controls.Add(lblAudioOpt);

            chkAudioUseDate = new ModernCheckBox();
            chkAudioUseDate.Text = "日期";
            chkAudioUseDate.AutoSize = true;
            chkAudioUseDate.Checked = false;
            top.Controls.Add(chkAudioUseDate);

            chkAudioUseFolder = new ModernCheckBox();
            chkAudioUseFolder.Text = "文件夹";
            chkAudioUseFolder.AutoSize = true;
            chkAudioUseFolder.Checked = false;
            top.Controls.Add(chkAudioUseFolder);

            chkAudioUseNumber = new ModernCheckBox();
            chkAudioUseNumber.Text = "数字";
            chkAudioUseNumber.AutoSize = true;
            chkAudioUseNumber.Checked = false;
            top.Controls.Add(chkAudioUseNumber);

            chkAudioPrefix = new ModernCheckBox();
            chkAudioPrefix.Text = "前缀";
            chkAudioPrefix.AutoSize = true;
            chkAudioPrefix.Checked = false;
            chkAudioPrefix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkAudioPrefix);

            txtAudioPrefix = new DashedTextBox();
            txtAudioPrefix.Width = 72;
            txtAudioPrefix.MaxLength = 40;
            txtAudioPrefix.Enabled = false;
            top.Controls.Add(txtAudioPrefix);

            chkAudioSuffix = new ModernCheckBox();
            chkAudioSuffix.Text = "后缀";
            chkAudioSuffix.AutoSize = true;
            chkAudioSuffix.Checked = false;
            chkAudioSuffix.CheckedChanged += delegate { UpdateButtonStates(); };
            top.Controls.Add(chkAudioSuffix);

            txtAudioSuffix = new DashedTextBox();
            txtAudioSuffix.Width = 72;
            txtAudioSuffix.MaxLength = 40;
            txtAudioSuffix.Enabled = false;
            top.Controls.Add(txtAudioSuffix);

            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;
            dgvAudioPreview = CreatePreviewGrid(false, true);
            WrapGrid(listHost, dgvAudioPreview, out vScrollAudioPreview, out hScrollAudioPreview);

            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblAudioStatus = new Label();
            lblAudioStatus.Text = "请选择音频文件夹，然后点击“开始命名”。";
            lblAudioStatus.AutoSize = false;
            lblAudioStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblAudioStatus.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(lblAudioStatus);

            btnAudioRescan = new RoundedButton();
            btnAudioRescan.Text = "重新扫描";
            btnAudioRescan.Size = new Size(110, 38);
            btnAudioRescan.Click += delegate(object s, EventArgs e) { btnAudioRename_Click(s, e); };
            bottom.Controls.Add(btnAudioRescan);
            btnAudioRescan.BringToFront();

            btnAudioDiscard = new RoundedButton();
            btnAudioDiscard.Text = "取消";
            btnAudioDiscard.Size = new Size(92, 38);
            btnAudioDiscard.Click += btnAudioDiscard_Click;
            bottom.Controls.Add(btnAudioDiscard);
            btnAudioDiscard.BringToFront();

            btnAudioConfirm = new RoundedButton();
            btnAudioConfirm.Text = "确认重命名";
            btnAudioConfirm.Size = new Size(130, 38);
            btnAudioConfirm.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnAudioConfirm.ForeColor = Color.White;
            btnAudioConfirm.BackColor = Color.FromArgb(0, 120, 212);
            btnAudioConfirm.FlatStyle = FlatStyle.Flat;
            btnAudioConfirm.FlatAppearance.BorderSize = 0;
            btnAudioConfirm.Click += btnAudioConfirm_Click;
            bottom.Controls.Add(btnAudioConfirm);
            btnAudioConfirm.BringToFront();
            lblAudioStatus.SendToBack();

            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            audioProgress = new DashedProgressBar();
            audioProgress.Minimum = 0;
            audioProgress.Maximum = 100;
            audioProgress.Value = 0;
            audioProgress.Location = new Point(12, 5);
            audioProgress.Size = new Size(1136, 16);
            audioProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(audioProgress);
            progressPanel.Resize += delegate
            {
                audioProgress.Location = new Point(12, 5);
                audioProgress.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            page.Controls.Add(listHost);
            page.Controls.Add(top);
            page.Controls.Add(progressPanel);
            page.Controls.Add(bottom);
            page.Resize += delegate { LayoutAudioPage(page); };
            top.Resize += delegate { LayoutAudioPage(page); };
            bottom.Resize += delegate { LayoutAudioPage(page); };
            tabAudio.Controls.Add(page);
            LayoutAudioPage(page);

            ToolTip audioTip = new ToolTip();
            audioTip.SetToolTip(btnAudioPick, "选择需要批量重命名的音频所在文件夹");
            audioTip.SetToolTip(btnAudioRename, "按所选重命名选项在下方列表生成重命名预览");
            audioTip.SetToolTip(btnAudioCancel, "终止正在进行的批量重命名操作");
            audioTip.SetToolTip(btnAudioRescan, "用当前音频文件夹重新扫描并生成重命名列表");
            audioTip.SetToolTip(btnAudioDiscard, "取消当前重命名预览并恢复本页初始状态");
            audioTip.SetToolTip(btnAudioConfirm, "按列表中所勾选的音频执行重命名");
            audioTip.SetToolTip(chkAudioUseDate, "使用音频文件的修改日期（yyyyMMdd）");
            audioTip.SetToolTip(chkAudioUseFolder, "使用音频所在文件夹的名称");
            audioTip.SetToolTip(chkAudioUseNumber, "在文件名末尾追加 -001、-002、-003… 四位数字并自动去重");
            audioTip.SetToolTip(chkAudioPrefix, "在音频文件名前增加自定义前缀（填写在右侧输入框）");
            audioTip.SetToolTip(txtAudioPrefix, "输入要添加的前缀文字");
            audioTip.SetToolTip(chkAudioSuffix, "在音频文件名中增加自定义后缀（填写在右侧输入框）");
            audioTip.SetToolTip(txtAudioSuffix, "输入要添加的后缀文字");
        }

        private void LayoutAudioPage(Panel page)
        {
            if (page == null || txtAudioFolder == null || btnAudioPick == null) return;
            int w = page.ClientSize.Width;
            int right = Math.Max(240, w - 12);
            btnAudioPick.Location = new Point(right - btnAudioPick.Width, 8);
            txtAudioFolder.Location = new Point(108, 10);
            txtAudioFolder.Size = new Size(Math.Max(120, btnAudioPick.Left - 108 - 10), 28);

            if (chkAudioUseNumber != null)
            {
                btnAudioCancel.Location = new Point(right - btnAudioCancel.Width, 52);
                btnAudioRename.Location = new Point(btnAudioCancel.Left - 10 - btnAudioRename.Width, 52);
                int x = btnAudioRename.Left - 24;
                chkAudioUseNumber.Location = new Point(x - chkAudioUseNumber.Width, 59);
                x = chkAudioUseNumber.Left - 18;
                chkAudioUseFolder.Location = new Point(x - chkAudioUseFolder.Width, 59);
                x = chkAudioUseFolder.Left - 18;
                chkAudioUseDate.Location = new Point(x - chkAudioUseDate.Width, 59);
                x = chkAudioUseDate.Left - 18;
                txtAudioSuffix.Location = new Point(x - txtAudioSuffix.Width, 54);
                x = txtAudioSuffix.Left - 5;
                chkAudioSuffix.Location = new Point(x - chkAudioSuffix.Width, 59);
                x = chkAudioSuffix.Left - 14;
                txtAudioPrefix.Location = new Point(x - txtAudioPrefix.Width, 54);
                x = txtAudioPrefix.Left - 5;
                chkAudioPrefix.Location = new Point(x - chkAudioPrefix.Width, 59);
                x = chkAudioPrefix.Left - 12;
                if (lblAudioOpt != null)
                {
                    lblAudioOpt.Location = new Point(x - lblAudioOpt.Width, 60);
                }
            }

            if (btnAudioConfirm != null && btnAudioConfirm.Parent != null)
            {
                Panel ab = (Panel)btnAudioConfirm.Parent;
                int ax = ab.ClientSize.Width - 12;
                btnAudioConfirm.Location = new Point(Math.Max(220, ax - btnAudioConfirm.Width), 14);
                ax = btnAudioConfirm.Left - 10;
                if (btnAudioDiscard != null) btnAudioDiscard.Location = new Point(Math.Max(120, ax - btnAudioDiscard.Width), 14);
                if (btnAudioDiscard != null) ax = btnAudioDiscard.Left - 10;
                if (btnAudioRescan != null) btnAudioRescan.Location = new Point(Math.Max(20, ax - btnAudioRescan.Width), 14);
            }
            if (lblAudioStatus != null && btnAudioRescan != null)
            {
                lblAudioStatus.Location = new Point(12, 21);
                lblAudioStatus.Size = new Size(Math.Max(120, btnAudioRescan.Left - 24), 24);
            }
        }

        /// <summary>构建“批量修改文档”标签页：自动将文档正文转换为适合阅读的 UTF-8 简体中文。</summary>
        private void BuildDocModifyPage()
        {
            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = UiPalette.Bg;

            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lbl = new Label();
            lbl.Text = "文档文件夹：";
            lbl.AutoSize = true;
            lbl.Location = new Point(12, 16);
            top.Controls.Add(lbl);

            txtDocModifyFolder = new DashedTextBox();
            txtDocModifyFolder.ReadOnly = true;
                        txtDocModifyFolder.Location = new Point(108, 10);
            txtDocModifyFolder.Size = new Size(600, 28);
            top.Controls.Add(txtDocModifyFolder);

            btnDocModifyPick = new RoundedButton();
            btnDocModifyPick.Text = "选择文件夹…";
            btnDocModifyPick.Size = new Size(126, 31);
            btnDocModifyPick.Click += btnDocModifyPick_Click;
            top.Controls.Add(btnDocModifyPick);

            btnDocModifyStart = new RoundedButton();
            btnDocModifyStart.Text = "开始扫描";
            btnDocModifyStart.Size = new Size(126, 34);
            btnDocModifyStart.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnDocModifyStart.ForeColor = Color.White;
            btnDocModifyStart.BackColor = Color.FromArgb(0, 120, 212);
            btnDocModifyStart.FlatStyle = FlatStyle.Flat;
            btnDocModifyStart.FlatAppearance.BorderSize = 0;
            btnDocModifyStart.Click += btnDocModifyStart_Click;
            top.Controls.Add(btnDocModifyStart);

            btnDocModifyCancel = new RoundedButton();
            btnDocModifyCancel.Text = "终止操作";
            btnDocModifyCancel.Size = new Size(110, 34);
            btnDocModifyCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnDocModifyCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnDocModifyCancel.BackColor = UiPalette.Surface;
            btnDocModifyCancel.FlatStyle = FlatStyle.Flat;
            btnDocModifyCancel.FlatAppearance.BorderSize = 1;
            btnDocModifyCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnDocModifyCancel.Click += delegate(object s, EventArgs e) { btnCancel_Click(s, e); };
            top.Controls.Add(btnDocModifyCancel);

            lblDocModifyDesc = new Label();
            lblDocModifyDesc.Text = "功能说明：调用豆包 AI 清理文档中的高频网址、英文乱码、高频空格和中文半角符号，并转换编码与繁体中文";
            lblDocModifyDesc.AutoSize = false;
            lblDocModifyDesc.AutoEllipsis = true;
            lblDocModifyDesc.ForeColor = Color.FromArgb(60, 70, 86);
            lblDocModifyDesc.TextAlign = ContentAlignment.MiddleLeft;
            top.Controls.Add(lblDocModifyDesc);

            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;
            dgvDocModifyPreview = CreateDocModifyGrid();
            WrapGrid(listHost, dgvDocModifyPreview, out vScrollDocModifyPreview, out hScrollDocModifyPreview);

            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblDocModifyStatus = new Label();
            lblDocModifyStatus.Text = "请选择文档文件夹，然后点击“开始扫描”。";
            lblDocModifyStatus.AutoSize = false;
            lblDocModifyStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblDocModifyStatus.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(lblDocModifyStatus);

            btnDocModifyRescan = new RoundedButton();
            btnDocModifyRescan.Text = "重新扫描";
            btnDocModifyRescan.Size = new Size(110, 38);
            btnDocModifyRescan.Click += delegate(object s, EventArgs e) { btnDocModifyStart_Click(s, e); };
            bottom.Controls.Add(btnDocModifyRescan);
            btnDocModifyRescan.BringToFront();

            btnDocModifyDiscard = new RoundedButton();
            btnDocModifyDiscard.Text = "取消";
            btnDocModifyDiscard.Size = new Size(92, 38);
            btnDocModifyDiscard.Click += btnDocModifyDiscard_Click;
            bottom.Controls.Add(btnDocModifyDiscard);
            btnDocModifyDiscard.BringToFront();

            btnDocModifyConfirm = new RoundedButton();
            btnDocModifyConfirm.Text = "确认修改";
            btnDocModifyConfirm.Size = new Size(130, 38);
            btnDocModifyConfirm.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnDocModifyConfirm.ForeColor = Color.White;
            btnDocModifyConfirm.BackColor = Color.FromArgb(0, 120, 212);
            btnDocModifyConfirm.FlatStyle = FlatStyle.Flat;
            btnDocModifyConfirm.FlatAppearance.BorderSize = 0;
            btnDocModifyConfirm.Click += btnDocModifyConfirm_Click;
            bottom.Controls.Add(btnDocModifyConfirm);
            btnDocModifyConfirm.BringToFront();
            lblDocModifyStatus.SendToBack();

            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            docModifyProgress = new DashedProgressBar();
            docModifyProgress.Minimum = 0;
            docModifyProgress.Maximum = 100;
            docModifyProgress.Value = 0;
            docModifyProgress.Location = new Point(12, 5);
            docModifyProgress.Size = new Size(1136, 16);
            docModifyProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(docModifyProgress);
            progressPanel.Resize += delegate
            {
                docModifyProgress.Location = new Point(12, 5);
                docModifyProgress.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            page.Controls.Add(listHost);
            page.Controls.Add(top);
            page.Controls.Add(progressPanel);
            page.Controls.Add(bottom);
            page.Resize += delegate { LayoutDocModifyPage(page); };
            top.Resize += delegate { LayoutDocModifyPage(page); };
            bottom.Resize += delegate { LayoutDocModifyPage(page); };
            tabModifyDoc.Controls.Add(page);
            LayoutDocModifyPage(page);

            ToolTip modifyTip = new ToolTip();
            modifyTip.SetToolTip(btnDocModifyPick, "选择需要批量清理和转换的文档所在文件夹");
            modifyTip.SetToolTip(btnDocModifyStart, "调用豆包 AI 扫描文档编码、繁体中文及高频网址、英文乱码、高频空格、中文半角符号等问题，确认后才会写入文件");
            modifyTip.SetToolTip(btnDocModifyCancel, "终止正在进行的批量修改文档操作");
            modifyTip.SetToolTip(btnDocModifyRescan, "使用当前文件夹重新调用豆包 AI 扫描并生成处理列表");
            modifyTip.SetToolTip(btnDocModifyDiscard, "取消当前处理列表并恢复本页初始状态");
            modifyTip.SetToolTip(btnDocModifyConfirm, "按列表中所勾选的文档执行豆包 AI 清理及编码、简体中文转换");
        }

        private void LayoutDocModifyPage(Panel page)
        {
            if (page == null || txtDocModifyFolder == null || btnDocModifyPick == null) return;
            int w = page.ClientSize.Width;
            int right = Math.Max(240, w - 12);
            btnDocModifyPick.Location = new Point(right - btnDocModifyPick.Width, 8);
            txtDocModifyFolder.Location = new Point(108, 10);
            txtDocModifyFolder.Size = new Size(Math.Max(120, btnDocModifyPick.Left - 108 - 10), 28);

            btnDocModifyCancel.Location = new Point(right - btnDocModifyCancel.Width, 52);
            btnDocModifyStart.Location = new Point(btnDocModifyCancel.Left - 10 - btnDocModifyStart.Width, 52);

            if (lblDocModifyDesc != null)
            {
                lblDocModifyDesc.Location = new Point(12, 57);
                lblDocModifyDesc.Size = new Size(Math.Max(120, btnDocModifyStart.Left - 24), 24);
            }

            if (btnDocModifyConfirm != null && btnDocModifyConfirm.Parent != null)
            {
                Panel bb = (Panel)btnDocModifyConfirm.Parent;
                int bx = bb.ClientSize.Width - 12;
                btnDocModifyConfirm.Location = new Point(Math.Max(220, bx - btnDocModifyConfirm.Width), 14);
                bx = btnDocModifyConfirm.Left - 10;
                if (btnDocModifyDiscard != null) btnDocModifyDiscard.Location = new Point(Math.Max(120, bx - btnDocModifyDiscard.Width), 14);
                if (btnDocModifyDiscard != null) bx = btnDocModifyDiscard.Left - 10;
                if (btnDocModifyRescan != null) btnDocModifyRescan.Location = new Point(Math.Max(20, bx - btnDocModifyRescan.Width), 14);
            }
            if (lblDocModifyStatus != null && btnDocModifyRescan != null)
            {
                lblDocModifyStatus.Location = new Point(12, 21);
                lblDocModifyStatus.Size = new Size(Math.Max(120, btnDocModifyRescan.Left - 24), 24);
            }
        }

        private DataGridView CreateDocModifyGrid()
        {
            DataGridView g = new DataGridView();
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = true;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.AutoGenerateColumns = false;
            g.ColumnHeadersHeight = 34;
            g.RowTemplate.Height = 30;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            g.CurrentCellDirtyStateChanged += delegate
            {
                try { if (g.IsCurrentCellDirty) g.CommitEdit(DataGridViewDataErrorContexts.Commit); }
                catch { }
            };

            DataGridViewCheckBoxColumn colCheck = new DataGridViewCheckBoxColumn();
            colCheck.HeaderText = "选择";
            colCheck.Width = 50;
            colCheck.Name = "mcolCheck";
            colCheck.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colCheck);

            DataGridViewTextBoxColumn colName = new DataGridViewTextBoxColumn();
            colName.HeaderText = "原文件名";
            colName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colName.FillWeight = 38;
            colName.MinimumWidth = 190;
            colName.Name = "mcolName";
            colName.ReadOnly = true;
            g.Columns.Add(colName);

            DataGridViewTextBoxColumn colEncoding = new DataGridViewTextBoxColumn();
            colEncoding.HeaderText = "检测编码";
            colEncoding.Width = 120;
            colEncoding.Name = "mcolEncoding";
            colEncoding.ReadOnly = true;
            colEncoding.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colEncoding);

            DataGridViewTextBoxColumn colPreview = new DataGridViewTextBoxColumn();
            colPreview.HeaderText = "处理说明";
            colPreview.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colPreview.FillWeight = 62;
            colPreview.MinimumWidth = 260;
            colPreview.Name = "mcolPreview";
            colPreview.ReadOnly = true;
            g.Columns.Add(colPreview);
            return g;
        }

        private void PopulateDocModifyPreview(DocModifyPlan plan)
        {
            if (dgvDocModifyPreview == null) return;
            dgvDocModifyPreview.SuspendLayout();
            dgvDocModifyPreview.Rows.Clear();
            if (plan != null)
            {
                foreach (DocModifyItem item in plan.Items)
                {
                    int idx = dgvDocModifyPreview.Rows.Add();
                    DataGridViewRow row = dgvDocModifyPreview.Rows[idx];
                    row.Tag = item;
                    bool can = item.CanModify;
                    row.Cells[0].Value = can;
                    row.Cells[0].ReadOnly = !can;
                    row.Cells[1].Value = item.FileName;
                    row.Cells[1].ToolTipText = item.FullPath;
                    row.Cells[2].Value = item.Supported ? (item.DetectedEncoding ?? "") : "—";
                    row.Cells[3].Value = can ? (item.Preview ?? "") : (item.Note ?? "");
                    if (!can) row.DefaultCellStyle.ForeColor = Color.FromArgb(150, 150, 150);
                }
            }
            dgvDocModifyPreview.ResumeLayout();
            dgvDocModifyPreview.ClearSelection();
            try
            {
                if (vScrollDocModifyPreview != null && hScrollDocModifyPreview != null)
                    SyncScroll(dgvDocModifyPreview, vScrollDocModifyPreview, hScrollDocModifyPreview);
                if (dgvDocModifyPreview.Rows.Count > 0) dgvDocModifyPreview.FirstDisplayedScrollingRowIndex = 0;
            }
            catch { }
        }

        private void ClearDocModifyPreview()
        {
            currentDocModifyPlan = null;
            if (dgvDocModifyPreview == null) return;
            dgvDocModifyPreview.Rows.Clear();
            try
            {
                if (vScrollDocModifyPreview != null && hScrollDocModifyPreview != null)
                    SyncScroll(dgvDocModifyPreview, vScrollDocModifyPreview, hScrollDocModifyPreview);
            }
            catch { }
        }

        private List<DocModifyItem> GetSelectedDocModifyItems()
        {
            List<DocModifyItem> list = new List<DocModifyItem>();
            if (dgvDocModifyPreview == null) return list;
            dgvDocModifyPreview.EndEdit();
            foreach (DataGridViewRow row in dgvDocModifyPreview.Rows)
            {
                DocModifyItem item = row.Tag as DocModifyItem;
                if (item == null || !item.CanModify) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) list.Add(item);
            }
            return list;
        }

        private bool TryPickDocModifyFolder(out string folder)
        {
            folder = "";
            string start = txtDocModifyFolder != null ? txtDocModifyFolder.Text.Trim() : "";
            if (start.Length == 0 || !Directory.Exists(start)) start = txtFolder != null ? txtFolder.Text.Trim() : "";
            using (FolderPickerForm picker = new FolderPickerForm(start))
            {
                if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedPath.Length == 0) return false;
                folder = picker.SelectedPath;
                return true;
            }
        }

        private void btnDocModifyPick_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy || docModifyBusy) return;
            string folder;
            if (!TryPickDocModifyFolder(out folder)) return;
            txtDocModifyFolder.Text = folder;
            ClearDocModifyPreview();
            docModifyProgress.Value = 0;
            lblDocModifyStatus.Text = "已选择文件夹，点击“开始扫描”调用豆包 AI 检测需要处理的文档。";
            UpdateButtonStates();
        }

        private async void btnDocModifyStart_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy || docModifyBusy) return;
            string folder = txtDocModifyFolder != null ? txtDocModifyFolder.Text.Trim() : "";
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                if (!TryPickDocModifyFolder(out folder)) return;
                txtDocModifyFolder.Text = folder;
            }
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "所选文件夹不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            docModifyBusy = true;
            docModifyCts = new CancellationTokenSource();
            CancellationToken ct = docModifyCts.Token;
            ClearDocModifyPreview();
            docModifyProgress.Value = 0;
            lblDocModifyStatus.Text = "正在调用豆包 AI 扫描文档编码、繁体中文及噪音内容，请稍候…";
            UpdateButtonStates();
            try
            {
                Progress<string> status = new Progress<string>(delegate(string s) { lblDocModifyStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    docModifyProgress.Value = Math.Max(0, Math.Min(100, v));
                });
                DocModifyPlan plan = await Task.Run(delegate { return DocumentBatchModifier.Scan(folder, status, progress, ct); });
                if (ct.IsCancellationRequested)
                {
                    ClearDocModifyPreview();
                    docModifyProgress.Value = 0;
                    lblDocModifyStatus.Text = "已取消文档扫描。";
                    return;
                }
                currentDocModifyPlan = plan;
                PopulateDocModifyPreview(plan);
                if (plan.Items.Count == 0)
                {
                    docModifyProgress.Value = 100;
                    lblDocModifyStatus.Text = "扫描完成：该文件夹下没有找到支持的文档文件。";
                    MessageBox.Show(this, "该文件夹下没有找到支持的文档文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (plan.ModifiableCount == 0)
                {
                    docModifyProgress.Value = 100;
                    lblDocModifyStatus.Text = string.Format("分析完成：共检查 {0} 个文档，均已是规范简体中文，豆包 AI 未发现需要清理的内容。", plan.Items.Count);
                    MessageBox.Show(this, "这些文档均已是规范简体中文，豆包 AI 未发现需要清理的内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    docModifyProgress.Value = 100;
                    lblDocModifyStatus.Text = string.Format("分析完成：共检查 {0} 个文档，其中 {1} 个需要清理或转换。请勾选需要处理的文档，再点击右下角“确认修改”。",
                        plan.Items.Count, plan.ModifiableCount);
                }
            }
            catch (OperationCanceledException)
            {
                ClearDocModifyPreview();
                docModifyProgress.Value = 0;
                lblDocModifyStatus.Text = "已取消文档扫描。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "分析文档出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblDocModifyStatus.Text = "分析文档出错";
            }
            finally
            {
                if (docModifyCts != null)
                {
                    docModifyCts.Dispose();
                    docModifyCts = null;
                }
                docModifyBusy = false;
                UpdateButtonStates();
            }
        }

        private async void btnDocModifyConfirm_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy || docModifyBusy) return;
            if (currentDocModifyPlan == null || dgvDocModifyPreview == null || dgvDocModifyPreview.Rows.Count == 0) return;

            List<DocModifyItem> selected = GetSelectedDocModifyItems();
            if (selected.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一个需要处理的文档。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            DialogResult r = MessageBox.Show(this,
                string.Format("确定要调用豆包 AI 清理并转换已勾选的 {0} 个文档吗？\r\n\r\n将清理高频网址、英文乱码、高频空格及中文半角符号；非 UTF-8 编码将转为 UTF-8，繁体中文将转为简体中文。修改后将直接写入原文件。", selected.Count),
                "确认批量修改文档", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes) return;

            DocModifyPlan plan = currentDocModifyPlan;
            docModifyBusy = true;
            docModifyCts = new CancellationTokenSource();
            CancellationToken ct = docModifyCts.Token;
            docModifyProgress.Value = 0;
            lblDocModifyStatus.Text = "正在调用豆包 AI 批量清理并转换文档，请稍候…";
            UpdateButtonStates();
            try
            {
                Progress<string> status = new Progress<string>(delegate(string s) { lblDocModifyStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    docModifyProgress.Value = Math.Max(0, Math.Min(100, v));
                });
                DocModifyResult res = await Task.Run(delegate { return DocumentBatchModifier.Execute(plan, selected, status, progress, ct); });
                if (res.Cancelled)
                {
                    ClearDocModifyPreview();
                    docModifyProgress.Value = 0;
                    lblDocModifyStatus.Text = string.Format("已取消批量修改：已处理 {0} 个文档。", res.Modified.Count);
                    MessageBox.Show(this, lblDocModifyStatus.Text, "批量修改文档", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (res.Success)
                {
                    ClearDocModifyPreview();
                    docModifyProgress.Value = 100;
                    lblDocModifyStatus.Text = string.Format("修改完成：已将 {0} 个文档清理并转换为适合阅读的简体中文。", res.Modified.Count);
                    MessageBox.Show(this, string.Format("豆包 AI 批量修改完成，已将 {0} 个文档清理并转换为适合阅读的 UTF-8 简体中文文档。", res.Modified.Count),
                        "批量修改文档", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    if (res.Modified.Count > 0) ClearDocModifyPreview();
                    else docModifyProgress.Value = 0;
                    lblDocModifyStatus.Text = string.Format("修改完成：成功 {0} 个，失败 {1} 个。", res.Modified.Count, res.Failed.Count);
                    string detail = string.Join("\r\n", res.Errors.ToArray());
                    MessageBox.Show(this, string.Format("已处理 {0} 个文档；有 {1} 个文档修改失败：\r\n{2}",
                        res.Modified.Count, res.Failed.Count, detail),
                        "批量修改文档", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "豆包 AI 批量修改文档出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblDocModifyStatus.Text = "批量修改文档出错";
            }
            finally
            {
                if (docModifyCts != null)
                {
                    docModifyCts.Dispose();
                    docModifyCts = null;
                }
                docModifyBusy = false;
                UpdateButtonStates();
            }
        }

        private void btnDocModifyDiscard_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy || docModifyBusy) return;
            ClearDocModifyPreview();
            if (txtDocModifyFolder != null) txtDocModifyFolder.Text = "";
            if (docModifyProgress != null) docModifyProgress.Value = 0;
            if (lblDocModifyStatus != null) lblDocModifyStatus.Text = "已取消批量修改，请重新选择文档文件夹后点击“开始扫描”。";
            UpdateButtonStates();
        }

        private void BuildEmptyPage()
        {
            Panel page = new Panel();
            page.Dock = DockStyle.Fill;
            page.BackColor = UiPalette.Bg;

            Panel top = new SurfacePanel { BottomBorder = true };
            top.Dock = DockStyle.Top;
            top.Height = 100;
            top.Padding = new Padding(12);

            Label lbl = new Label();
            lbl.Text = "目标文件夹：";
            lbl.AutoSize = true;
            lbl.Location = new Point(12, 16);
            top.Controls.Add(lbl);

            txtEmptyFolder = new DashedTextBox();
            txtEmptyFolder.ReadOnly = true;
                        txtEmptyFolder.Location = new Point(108, 10);
            txtEmptyFolder.Size = new Size(600, 28);
            top.Controls.Add(txtEmptyFolder);

            btnEmptyPick = new RoundedButton();
            btnEmptyPick.Text = "选择文件夹…";
            btnEmptyPick.Size = new Size(126, 31);
            btnEmptyPick.Click += btnEmptyPick_Click;
            top.Controls.Add(btnEmptyPick);

            btnEmptyScan = new RoundedButton();
            btnEmptyScan.Text = "开始扫描";
            btnEmptyScan.Size = new Size(126, 34);
            btnEmptyScan.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnEmptyScan.ForeColor = Color.White;
            btnEmptyScan.BackColor = Color.FromArgb(0, 120, 212);
            btnEmptyScan.FlatStyle = FlatStyle.Flat;
            btnEmptyScan.FlatAppearance.BorderSize = 0;
            btnEmptyScan.Click += btnEmptyScan_Click;
            top.Controls.Add(btnEmptyScan);

            btnEmptyCancel = new RoundedButton();
            btnEmptyCancel.Text = "终止操作";
            btnEmptyCancel.Size = new Size(110, 34);
            btnEmptyCancel.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            btnEmptyCancel.ForeColor = Color.FromArgb(60, 60, 60);
            btnEmptyCancel.BackColor = UiPalette.Surface;
            btnEmptyCancel.FlatStyle = FlatStyle.Flat;
            btnEmptyCancel.FlatAppearance.BorderSize = 1;
            btnEmptyCancel.FlatAppearance.BorderColor = Color.FromArgb(180, 180, 180);
            btnEmptyCancel.Click += delegate(object s, EventArgs e) { btnCancel_Click(s, e); };
            top.Controls.Add(btnEmptyCancel);

            Panel listHost = new Panel();
            listHost.Dock = DockStyle.Fill;
            listHost.BackColor = Color.White;
            dgvEmpty = CreateEmptyGrid();
            WrapGrid(listHost, dgvEmpty, out vScrollEmpty, out hScrollEmpty);

            Panel bottom = new SurfacePanel { TopBorder = true };
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 84;
            bottom.Padding = new Padding(12, 8, 12, 8);

            lblEmptyStatus = new Label();
            lblEmptyStatus.Text = "请选择目标文件夹，然后点击“开始扫描”查找空白文件夹。";
            lblEmptyStatus.AutoSize = false;
            lblEmptyStatus.ForeColor = Color.FromArgb(100, 100, 100);
            lblEmptyStatus.TextAlign = ContentAlignment.MiddleLeft;
            bottom.Controls.Add(lblEmptyStatus);

            btnEmptyRescan = new RoundedButton();
            btnEmptyRescan.Text = "重新扫描";
            btnEmptyRescan.Size = new Size(110, 38);
            btnEmptyRescan.Click += delegate(object s, EventArgs e) { btnEmptyScan_Click(s, e); };
            bottom.Controls.Add(btnEmptyRescan);
            btnEmptyRescan.BringToFront();

            btnEmptyToggle = new RoundedButton();
            btnEmptyToggle.Text = "选择 / 取消";
            btnEmptyToggle.Size = new Size(120, 38);
            btnEmptyToggle.Click += btnEmptyToggle_Click;
            bottom.Controls.Add(btnEmptyToggle);
            btnEmptyToggle.BringToFront();

            btnEmptyDelete = new RoundedButton();
            btnEmptyDelete.Text = "确认删除";
            btnEmptyDelete.Size = new Size(130, 38);
            btnEmptyDelete.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            btnEmptyDelete.ForeColor = Color.White;
            btnEmptyDelete.BackColor = Color.FromArgb(196, 43, 28);
            btnEmptyDelete.FlatStyle = FlatStyle.Flat;
            btnEmptyDelete.FlatAppearance.BorderSize = 0;
            btnEmptyDelete.Click += btnEmptyDelete_Click;
            bottom.Controls.Add(btnEmptyDelete);
            btnEmptyDelete.BringToFront();
            lblEmptyStatus.SendToBack();

            Panel progressPanel = new SurfacePanel();
            progressPanel.Dock = DockStyle.Bottom;
            progressPanel.Height = 26;
            progressPanel.BackColor = UiPalette.Bg;

            emptyProgress = new DashedProgressBar();
            emptyProgress.Minimum = 0;
            emptyProgress.Maximum = 100;
            emptyProgress.Value = 0;
            emptyProgress.Location = new Point(12, 5);
            emptyProgress.Size = new Size(1136, 16);
            emptyProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            progressPanel.Controls.Add(emptyProgress);
            progressPanel.Resize += delegate
            {
                emptyProgress.Location = new Point(12, 5);
                emptyProgress.Size = new Size(Math.Max(100, progressPanel.ClientSize.Width - 24), 16);
            };

            page.Controls.Add(listHost);
            page.Controls.Add(top);
            page.Controls.Add(progressPanel);
            page.Controls.Add(bottom);
            page.Resize += delegate { LayoutEmptyPage(page); };
            top.Resize += delegate { LayoutEmptyPage(page); };
            bottom.Resize += delegate { LayoutEmptyPage(page); };
            tabEmpty.Controls.Add(page);
            LayoutEmptyPage(page);

            ToolTip emptyTip = new ToolTip();
            emptyTip.SetToolTip(btnEmptyPick, "选择需要清理空白文件夹的目录");
            emptyTip.SetToolTip(btnEmptyScan, "扫描该目录及其所有子文件夹中的空白文件夹");
            emptyTip.SetToolTip(btnEmptyCancel, "终止正在进行的空白文件夹扫描或清理操作");
            emptyTip.SetToolTip(btnEmptyRescan, "重新扫描当前目录中的空白文件夹");
            emptyTip.SetToolTip(btnEmptyToggle, "一键勾选 / 取消勾选所有空白文件夹");
            emptyTip.SetToolTip(btnEmptyDelete, "永久删除已勾选的空白文件夹（会再次确认）");
        }

        private void LayoutEmptyPage(Panel page)
        {
            if (page == null || txtEmptyFolder == null || btnEmptyPick == null) return;
            int w = page.ClientSize.Width;
            int right = Math.Max(240, w - 12);
            btnEmptyPick.Location = new Point(right - btnEmptyPick.Width, 8);
            txtEmptyFolder.Location = new Point(108, 10);
            txtEmptyFolder.Size = new Size(Math.Max(120, btnEmptyPick.Left - 108 - 10), 28);
            btnEmptyCancel.Location = new Point(right - btnEmptyCancel.Width, 52);
            btnEmptyScan.Location = new Point(btnEmptyCancel.Left - 10 - btnEmptyScan.Width, 52);

            if (btnEmptyDelete != null && btnEmptyDelete.Parent != null)
            {
                Panel bottom = (Panel)btnEmptyDelete.Parent;
                int x = bottom.ClientSize.Width - 12;
                btnEmptyDelete.Location = new Point(Math.Max(220, x - btnEmptyDelete.Width), 14);
                x = btnEmptyDelete.Left - 10;
                btnEmptyToggle.Location = new Point(x - btnEmptyToggle.Width, 14);
                x = btnEmptyToggle.Left - 10;
                btnEmptyRescan.Location = new Point(x - btnEmptyRescan.Width, 14);
                lblEmptyStatus.Location = new Point(12, 21);
                lblEmptyStatus.Size = new Size(Math.Max(120, btnEmptyRescan.Left - 24), 24);
            }
        }

        private DataGridView CreateEmptyGrid()
        {
            DataGridView g = new DataGridView();
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = true;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.GridColor = Color.FromArgb(233, 239, 247);
            g.AutoGenerateColumns = false;
            g.ColumnHeadersHeight = 34;
            g.RowTemplate.Height = 30;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = UiPalette.HeaderBg;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            g.CurrentCellDirtyStateChanged += delegate
            {
                try { if (g.IsCurrentCellDirty) g.CommitEdit(DataGridViewDataErrorContexts.Commit); }
                catch { }
            };

            DataGridViewCheckBoxColumn colCheck = new DataGridViewCheckBoxColumn();
            colCheck.HeaderText = "选择";
            colCheck.Width = 50;
            colCheck.Name = "ecolCheck";
            colCheck.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.Columns.Add(colCheck);

            DataGridViewTextBoxColumn colPath = new DataGridViewTextBoxColumn();
            colPath.HeaderText = "文件夹路径";
            colPath.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colPath.MinimumWidth = 340;
            colPath.Name = "ecolPath";
            colPath.ReadOnly = true;
            g.Columns.Add(colPath);

            DataGridViewTextBoxColumn colTime = new DataGridViewTextBoxColumn();
            colTime.HeaderText = "修改时间";
            colTime.Width = 150;
            colTime.Name = "ecolTime";
            colTime.ReadOnly = true;
            g.Columns.Add(colTime);

            DataGridViewTextBoxColumn colNote = new DataGridViewTextBoxColumn();
            colNote.HeaderText = "说明";
            colNote.Width = 190;
            colNote.Name = "ecolNote";
            colNote.ReadOnly = true;
            g.Columns.Add(colNote);
            return g;
        }

        private void PopulateEmptyPreview(EmptyFolderPlan plan)
        {
            if (dgvEmpty == null) return;
            dgvEmpty.SuspendLayout();
            dgvEmpty.Rows.Clear();
            if (plan != null)
            {
                foreach (EmptyFolderItem item in plan.Items)
                {
                    int idx = dgvEmpty.Rows.Add();
                    DataGridViewRow row = dgvEmpty.Rows[idx];
                    row.Tag = item;
                    row.Cells[0].Value = true;
                    row.Cells[1].Value = item.FullPath;
                    row.Cells[2].Value = item.Modified == DateTime.MinValue ? "—" : item.Modified.ToString("yyyy-MM-dd HH:mm:ss");
                    row.Cells[3].Value = item.Note ?? "";
                }
            }
            dgvEmpty.ResumeLayout();
            dgvEmpty.ClearSelection();
            try
            {
                if (vScrollEmpty != null && hScrollEmpty != null)
                    SyncScroll(dgvEmpty, vScrollEmpty, hScrollEmpty);
                if (dgvEmpty.Rows.Count > 0) dgvEmpty.FirstDisplayedScrollingRowIndex = 0;
            }
            catch { }
        }

        private void ClearEmptyPreview()
        {
            if (dgvEmpty == null) return;
            dgvEmpty.Rows.Clear();
            try
            {
                if (vScrollEmpty != null && hScrollEmpty != null)
                    SyncScroll(dgvEmpty, vScrollEmpty, hScrollEmpty);
            }
            catch { }
        }

        private List<EmptyFolderItem> GetSelectedEmptyItems()
        {
            List<EmptyFolderItem> list = new List<EmptyFolderItem>();
            if (dgvEmpty == null) return list;
            dgvEmpty.EndEdit();
            foreach (DataGridViewRow row in dgvEmpty.Rows)
            {
                EmptyFolderItem item = row.Tag as EmptyFolderItem;
                if (item == null) continue;
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                if (chk) list.Add(item);
            }
            return list;
        }

        private bool TryPickEmptyFolder(out string folder)
        {
            folder = "";
            string start = txtEmptyFolder != null ? txtEmptyFolder.Text.Trim() : "";
            if (start.Length == 0 || !Directory.Exists(start)) start = txtFolder != null ? txtFolder.Text.Trim() : "";
            using (FolderPickerForm picker = new FolderPickerForm(start))
            {
                if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedPath.Length == 0) return false;
                folder = picker.SelectedPath;
                return true;
            }
        }

        private void btnEmptyPick_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            string folder;
            if (!TryPickEmptyFolder(out folder)) return;
            txtEmptyFolder.Text = folder;
            ClearEmptyPreview();
            emptyProgress.Value = 0;
            lblEmptyStatus.Text = "已选择文件夹，点击“开始扫描”查找其中的空白文件夹。";
            UpdateButtonStates();
        }

        private async void btnEmptyScan_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            string folder = txtEmptyFolder != null ? txtEmptyFolder.Text.Trim() : "";
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                if (!TryPickEmptyFolder(out folder)) return;
                txtEmptyFolder.Text = folder;
            }
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "所选文件夹不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            emptyBusy = true;
            emptyCts = new CancellationTokenSource();
            CancellationToken ct = emptyCts.Token;
            ClearEmptyPreview();
            emptyProgress.Value = 0;
            lblEmptyStatus.Text = "正在扫描空白文件夹，请稍候…";
            UpdateButtonStates();
            try
            {
                Progress<string> status = new Progress<string>(delegate(string s) { lblEmptyStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    emptyProgress.Value = Math.Max(0, Math.Min(100, v));
                });
                EmptyFolderPlan plan = await Task.Run(delegate { return EmptyFolderCleaner.Scan(folder, status, progress, ct); });
                if (ct.IsCancellationRequested)
                {
                    ClearEmptyPreview();
                    emptyProgress.Value = 0;
                    lblEmptyStatus.Text = "已终止空白文件夹扫描。";
                    return;
                }
                PopulateEmptyPreview(plan);
                if (plan.Items.Count == 0)
                {
                    emptyProgress.Value = 100;
                    lblEmptyStatus.Text = "扫描完成：该文件夹下没有发现空白文件夹。";
                    MessageBox.Show(this, "该文件夹下没有发现空白文件夹。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    emptyProgress.Value = 100;
                    lblEmptyStatus.Text = string.Format("扫描完成：共找到 {0} 个空白文件夹。请勾选需要删除的文件夹，再点击右下角“确认删除”。", plan.Items.Count);
                }
            }
            catch (OperationCanceledException)
            {
                ClearEmptyPreview();
                emptyProgress.Value = 0;
                lblEmptyStatus.Text = "已终止空白文件夹扫描。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "扫描空白文件夹出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblEmptyStatus.Text = "扫描空白文件夹出错";
            }
            finally
            {
                if (emptyCts != null)
                {
                    emptyCts.Dispose();
                    emptyCts = null;
                }
                emptyBusy = false;
                UpdateButtonStates();
            }
        }

        private void btnEmptyToggle_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy || dgvEmpty == null) return;
            dgvEmpty.EndEdit();
            foreach (DataGridViewRow row in dgvEmpty.Rows)
            {
                object v = row.Cells[0].Value;
                bool chk = v is bool && (bool)v;
                row.Cells[0].Value = !chk;
            }
            dgvEmpty.ClearSelection();
        }

        private async void btnEmptyDelete_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            List<EmptyFolderItem> selected = GetSelectedEmptyItems();
            if (selected.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一个需要删除的空白文件夹。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            DialogResult r = MessageBox.Show(this,
                string.Format("确定要永久删除已勾选的 {0} 个空白文件夹吗？\r\n\r\n这些文件夹内没有文件；删除后无法恢复。", selected.Count),
                "确认删除空白文件夹", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes) return;

            emptyBusy = true;
            emptyCts = new CancellationTokenSource();
            CancellationToken ct = emptyCts.Token;
            lblEmptyStatus.Text = "正在删除空白文件夹，请稍候…";
            UpdateButtonStates();
            try
            {
                EmptyFolderDeleteResult res = await Task.Run(delegate { return EmptyFolderCleaner.Delete(selected, ct); });
                int n = res.Deleted.Count;
                ClearEmptyPreview();
                if (res.Success)
                {
                    emptyProgress.Value = 100;
                    lblEmptyStatus.Text = string.Format("清理完成：已删除 {0} 个空白文件夹。", n);
                    MessageBox.Show(this, string.Format("清理完成，共删除 {0} 个空白文件夹。", n), "清理空白文件夹", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    emptyProgress.Value = 0;
                    lblEmptyStatus.Text = string.Format("清理完成：已删除 {0} 个，有 {1} 个未能删除。", n, res.Failed.Count);
                    string msg = string.Format("已删除 {0} 个空白文件夹，以下 {1} 个未能删除：\r\n{2}", n, res.Failed.Count, res.Error);
                    MessageBox.Show(this, msg, "清理空白文件夹", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (OperationCanceledException)
            {
                ClearEmptyPreview();
                emptyProgress.Value = 0;
                lblEmptyStatus.Text = "已终止空白文件夹清理。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "删除空白文件夹出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblEmptyStatus.Text = "删除空白文件夹出错";
            }
            finally
            {
                if (emptyCts != null)
                {
                    emptyCts.Dispose();
                    emptyCts = null;
                }
                emptyBusy = false;
                UpdateButtonStates();
            }
        }

        private bool TryPickImageFolder(out string folder)
        {
            folder = "";
            string start = txtImageFolder != null ? txtImageFolder.Text.Trim() : "";
            if (start.Length == 0 || !Directory.Exists(start)) start = txtFolder != null ? txtFolder.Text.Trim() : "";
            using (FolderPickerForm picker = new FolderPickerForm(start))
            {
                if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedPath.Length == 0) return false;
                folder = picker.SelectedPath;
                return true;
            }
        }

        private void btnImagePick_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            string folder;
            if (!TryPickImageFolder(out folder)) return;
            txtImageFolder.Text = folder;
            ClearImagePreview();
            imageProgress.Value = 0;
            lblImageStatus.Text = "已选择文件夹，点击“开始命名”读取图片日期并生成重命名列表。";
            UpdateButtonStates();
        }

        private async void btnImageRename_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            ImageRenameOptions options = new ImageRenameOptions();
            options.UsePrefix = chkImgPrefix != null && chkImgPrefix.Checked;
            options.Prefix = txtImgPrefix != null ? txtImgPrefix.Text.Trim() : "";
            options.UseSuffix = chkImgSuffix != null && chkImgSuffix.Checked;
            options.Suffix = txtImgSuffix != null ? txtImgSuffix.Text.Trim() : "";
            options.UseDate = chkImgUseDate.Checked;
            options.UseFolderName = chkImgUseFolder.Checked;
            options.UseNumber = chkImgUseNumber.Checked;
            if (options.UsePrefix && DocumentBatchRenamer.SanitizeTitle(options.Prefix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“前缀”，请输入有效的前缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtImgPrefix != null) txtImgPrefix.FocusInput();
                return;
            }
            if (options.UseSuffix && DocumentBatchRenamer.SanitizeTitle(options.Suffix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“后缀”，请输入有效的后缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtImgSuffix != null) txtImgSuffix.FocusInput();
                return;
            }
            if (!options.AnySelected)
            {
                MessageBox.Show(this, "请至少勾选一个重命名选项：前缀、后缀、日期、文件夹或数字。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string folder = txtImageFolder != null ? txtImageFolder.Text.Trim() : "";
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                if (!TryPickImageFolder(out folder)) return;
                txtImageFolder.Text = folder;
            }
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "所选文件夹不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            imageBusy = true;
            imageCts = new CancellationTokenSource();
            CancellationToken ct = imageCts.Token;
            imageProgress.Value = 0;
            lblImageStatus.Text = "正在查找图片并读取图片信息，请稍候…";
            UpdateButtonStates();
            try
            {
                bool includeSub = true; // 已移除“包含子文件夹”选项，沿用原默认行为：包含子文件夹
                Progress<string> status = new Progress<string>(delegate(string s) { lblImageStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    imageProgress.Value = Math.Max(0, Math.Min(100, v));
                });
                ImageBatchPlan plan = await Task.Run(delegate { return ImageBatchRenamer.BuildPlan(folder, includeSub, options, status, progress, ct); });
                if (ct.IsCancellationRequested)
                {
                    lblImageStatus.Text = "已取消批量重命名。";
                    imageProgress.Value = 0;
                    return;
                }

                if (plan.TotalImages == 0)
                {
                    imageProgress.Value = 100;
                    lblImageStatus.Text = "未找到支持的图片文件。";
                    MessageBox.Show(this, "该文件夹中没有找到可识别的图片文件。\n\n支持：JPG、JPEG、PNG、BMP、GIF、TIFF、WebP、HEIC 等。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                imageProgress.Value = 100;
                PopulateImagePreview(plan);
                lblImageStatus.Text = string.Format("图片日期识别完成：共 {0} 张图片，可重命名 {1} 张，跳过 {2} 张。请勾选需要重命名的图片，再点击右下角“确认重命名”。",
                    plan.TotalImages, plan.RenamableCount, plan.SkippedCount);
            }
            catch (OperationCanceledException)
            {
                lblImageStatus.Text = "已取消批量重命名。";
                imageProgress.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名图片出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblImageStatus.Text = "批量重命名图片出错";
            }
            finally
            {
                if (imageCts != null)
                {
                    imageCts.Dispose();
                    imageCts = null;
                }
                imageBusy = false;
                UpdateButtonStates();
            }
        }

        private async void btnImageConfirm_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            if (currentImagePlan == null || dgvImagePreview == null || dgvImagePreview.Rows.Count == 0) return;

            // 防止用户在生成预览后修改勾选项，导致列表中的新文件名与当前选项不一致
            if (currentImagePlan.UsePrefix != chkImgPrefix.Checked
                || currentImagePlan.UseSuffix != chkImgSuffix.Checked
                || (chkImgPrefix.Checked && currentImagePlan.Prefix != (txtImgPrefix.Text ?? "").Trim())
                || (chkImgSuffix.Checked && currentImagePlan.Suffix != (txtImgSuffix.Text ?? "").Trim())
                || currentImagePlan.UseDate != chkImgUseDate.Checked
                || currentImagePlan.UseFolderName != chkImgUseFolder.Checked
                || currentImagePlan.UseNumber != chkImgUseNumber.Checked)
            {
                ClearImagePreview();
                imageProgress.Value = 0;
                lblImageStatus.Text = "重命名选项已更改，请重新点击“开始命名”生成重命名列表。";
                UpdateButtonStates();
                return;
            }

            List<ImageRenameItem> selected = GetSelectedImageItems();
            if (selected.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一张需要重命名的图片。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            imageBusy = true;
            imageCts = new CancellationTokenSource();
            lblImageStatus.Text = "正在批量重命名图片，请稍候…";
            UpdateButtonStates();
            try
            {
                BatchRenameResult res = await Task.Run(delegate { return ImageBatchRenamer.Execute(selected); });
                ApplyImageRenameResult(res);
                if (res.Success)
                {
                    ClearImagePreview();
                    imageProgress.Value = 100;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名图片出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblImageStatus.Text = "批量重命名图片出错";
            }
            finally
            {
                if (imageCts != null)
                {
                    imageCts.Dispose();
                    imageCts = null;
                }
                imageBusy = false;
                UpdateButtonStates();
            }
        }

        private void ApplyImageRenameResult(BatchRenameResult res)
        {
            if (!res.Success)
            {
                lblImageStatus.Text = "批量重命名失败。";
                MessageBox.Show(this, "批量重命名失败：\r\n" + res.Error, "批量重命名图片", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            int n = res.Renamed.Count;
            lblImageStatus.Text = string.Format("批量重命名完成：成功重命名 {0} 张图片。", n);
            MessageBox.Show(this, string.Format("批量重命名完成，共重命名 {0} 张图片。", n), "批量重命名图片", MessageBoxButtons.OK, MessageBoxIcon.Information);

            // 如果当前重复文件列表包含被重命名的图片，同步更新列表与推荐结果
            if (n > 0 && scanRoot.Length > 0 && allEntries.Count > 0)
            {
                Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, string> kv in res.Renamed) map[kv.Key] = kv.Value;
                bool changed = false;
                foreach (FileEntry fe in allEntries)
                {
                    string newPath;
                    if (map.TryGetValue(fe.FullPath, out newPath))
                    {
                        fe.FullPath = newPath;
                        fe.Name = Path.GetFileName(newPath);
                        changed = true;
                    }
                }
                if (changed)
                {
                    foreach (DupGroup g in currentGroups) DuplicateScanner.RefreshGroupKeep(g);
                    try
                    {
                        if (Directory.Exists(scanRoot))
                            currentFolders = DuplicateScanner.ComputeFolderRecommendations(scanRoot, allEntries, currentGroups);
                    }
                    catch { }
                    PopulateFileGrid();
                    PopulateFolderGrid();
                    UpdateSummary();
                    UpdateButtonStates();
                }
            }
        }

        private bool TryPickAudioFolder(out string folder)
        {
            folder = "";
            string start = txtAudioFolder != null ? txtAudioFolder.Text.Trim() : "";
            if (start.Length == 0 || !Directory.Exists(start)) start = txtFolder != null ? txtFolder.Text.Trim() : "";
            using (FolderPickerForm picker = new FolderPickerForm(start))
            {
                if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedPath.Length == 0) return false;
                folder = picker.SelectedPath;
                return true;
            }
        }

        private void btnAudioPick_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            string folder;
            if (!TryPickAudioFolder(out folder)) return;
            txtAudioFolder.Text = folder;
            ClearAudioPreview();
            audioProgress.Value = 0;
            lblAudioStatus.Text = "已选择文件夹，点击“开始命名”读取音频信息并生成重命名列表。";
            UpdateButtonStates();
        }

        private async void btnAudioRename_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            AudioRenameOptions options = new AudioRenameOptions();
            options.UsePrefix = chkAudioPrefix != null && chkAudioPrefix.Checked;
            options.Prefix = txtAudioPrefix != null ? txtAudioPrefix.Text.Trim() : "";
            options.UseSuffix = chkAudioSuffix != null && chkAudioSuffix.Checked;
            options.Suffix = txtAudioSuffix != null ? txtAudioSuffix.Text.Trim() : "";
            options.UseDate = chkAudioUseDate.Checked;
            options.UseFolderName = chkAudioUseFolder.Checked;
            options.UseNumber = chkAudioUseNumber.Checked;
            if (options.UsePrefix && DocumentBatchRenamer.SanitizeTitle(options.Prefix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“前缀”，请输入有效的前缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtAudioPrefix != null) txtAudioPrefix.FocusInput();
                return;
            }
            if (options.UseSuffix && DocumentBatchRenamer.SanitizeTitle(options.Suffix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“后缀”，请输入有效的后缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtAudioSuffix != null) txtAudioSuffix.FocusInput();
                return;
            }
            string folder = txtAudioFolder != null ? txtAudioFolder.Text.Trim() : "";
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                if (!TryPickAudioFolder(out folder)) return;
                txtAudioFolder.Text = folder;
            }
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "所选文件夹不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            audioBusy = true;
            audioCts = new CancellationTokenSource();
            CancellationToken ct = audioCts.Token;
            audioProgress.Value = 0;
            lblAudioStatus.Text = "正在查找音频并读取音频信息，请稍候…";
            UpdateButtonStates();
            try
            {
                bool includeSub = true;
                Progress<string> status = new Progress<string>(delegate(string s) { lblAudioStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    audioProgress.Value = Math.Max(0, Math.Min(100, v));
                });
                AudioBatchPlan plan = await Task.Run(delegate { return AudioBatchRenamer.BuildPlan(folder, includeSub, options, status, progress, ct); });
                if (ct.IsCancellationRequested)
                {
                    lblAudioStatus.Text = "已取消批量重命名。";
                    audioProgress.Value = 0;
                    return;
                }

                if (plan.TotalAudios == 0)
                {
                    audioProgress.Value = 100;
                    lblAudioStatus.Text = "未找到支持的音频文件。";
                    MessageBox.Show(this, "该文件夹中没有找到可识别的音频文件。\n\n支持：MP3、WAV、FLAC、AAC、M4A、WMA、OGG、OPUS、APE 等。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                audioProgress.Value = 100;
                PopulateAudioPreview(plan);
                lblAudioStatus.Text = string.Format("音频信息读取完成：共 {0} 个音频，可重命名 {1} 个，跳过 {2} 个。请勾选需要重命名的音频，再点击右下角“确认重命名”。",
                    plan.TotalAudios, plan.RenamableCount, plan.SkippedCount);
            }
            catch (OperationCanceledException)
            {
                lblAudioStatus.Text = "已取消批量重命名。";
                audioProgress.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名音频出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblAudioStatus.Text = "批量重命名音频出错";
            }
            finally
            {
                if (audioCts != null)
                {
                    audioCts.Dispose();
                    audioCts = null;
                }
                audioBusy = false;
                UpdateButtonStates();
            }
        }

        private async void btnAudioConfirm_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            if (currentAudioPlan == null || dgvAudioPreview == null || dgvAudioPreview.Rows.Count == 0) return;

            if (currentAudioPlan.UsePrefix != chkAudioPrefix.Checked
                || currentAudioPlan.UseSuffix != chkAudioSuffix.Checked
                || (chkAudioPrefix.Checked && currentAudioPlan.Prefix != (txtAudioPrefix.Text ?? "").Trim())
                || (chkAudioSuffix.Checked && currentAudioPlan.Suffix != (txtAudioSuffix.Text ?? "").Trim())
                || currentAudioPlan.UseDate != chkAudioUseDate.Checked
                || currentAudioPlan.UseFolderName != chkAudioUseFolder.Checked
                || currentAudioPlan.UseNumber != chkAudioUseNumber.Checked)
            {
                ClearAudioPreview();
                audioProgress.Value = 0;
                lblAudioStatus.Text = "重命名选项已更改，请重新点击“开始命名”生成重命名列表。";
                UpdateButtonStates();
                return;
            }

            List<AudioRenameItem> selected = GetSelectedAudioItems();
            if (selected.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一个需要重命名的音频。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            audioBusy = true;
            audioCts = new CancellationTokenSource();
            lblAudioStatus.Text = "正在批量重命名音频，请稍候…";
            UpdateButtonStates();
            try
            {
                BatchRenameResult res = await Task.Run(delegate { return AudioBatchRenamer.Execute(selected); });
                ApplyAudioRenameResult(res);
                if (res.Success)
                {
                    ClearAudioPreview();
                    audioProgress.Value = 100;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名音频出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblAudioStatus.Text = "批量重命名音频出错";
            }
            finally
            {
                if (audioCts != null)
                {
                    audioCts.Dispose();
                    audioCts = null;
                }
                audioBusy = false;
                UpdateButtonStates();
            }
        }

        private void ApplyAudioRenameResult(BatchRenameResult res)
        {
            if (!res.Success)
            {
                lblAudioStatus.Text = "批量重命名失败。";
                MessageBox.Show(this, "批量重命名失败：\r\n" + res.Error, "批量重命名音频", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            int n = res.Renamed.Count;
            lblAudioStatus.Text = string.Format("批量重命名完成：成功重命名 {0} 个音频。", n);
            MessageBox.Show(this, string.Format("批量重命名完成，共重命名 {0} 个音频。", n), "批量重命名音频", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (n > 0 && scanRoot.Length > 0 && allEntries.Count > 0)
            {
                Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, string> kv in res.Renamed) map[kv.Key] = kv.Value;
                bool changed = false;
                foreach (FileEntry fe in allEntries)
                {
                    string newPath;
                    if (map.TryGetValue(fe.FullPath, out newPath))
                    {
                        fe.FullPath = newPath;
                        fe.Name = Path.GetFileName(newPath);
                        changed = true;
                    }
                }
                if (changed)
                {
                    foreach (DupGroup g in currentGroups) DuplicateScanner.RefreshGroupKeep(g);
                    try
                    {
                        if (Directory.Exists(scanRoot))
                            currentFolders = DuplicateScanner.ComputeFolderRecommendations(scanRoot, allEntries, currentGroups);
                    }
                    catch { }
                    PopulateFileGrid();
                    PopulateFolderGrid();
                    UpdateSummary();
                    UpdateButtonStates();
                }
            }
        }

        private void LayoutTop()
        {
            Panel p = (Panel)btnBrowse.Parent;
            int w = p.ClientSize.Width;
            btnBrowse.Location = new Point(w - 12 - btnBrowse.Width, 8);
            txtFolder.Location = new Point(108, 10);
            txtFolder.Size = new Size(Math.Max(120, btnBrowse.Left - 108 - 10), 28);

            // 第二行控件统一布局：功能按钮靠右，多选项放在按钮左侧
            int right = w - 12;
            int yBtn = 52;
            int yChk = 59;
            btnCancel.Location = new Point(right - btnCancel.Width, yBtn);
            btnScan.Location = new Point(btnCancel.Left - 10 - btnScan.Width, yBtn);
            int x2 = btnScan.Left - 24;
            chkRecycle.Location = new Point(x2 - chkRecycle.Width, yChk);
            int x3 = chkRecycle.Left - 18;
            chkSub.Location = new Point(x3 - chkSub.Width, yChk);
        }

        private void LayoutBottom()
        {
            Panel bottom = (Panel)btnDelete.Parent;
            int x = bottom.ClientSize.Width - 12;
            btnDelete.Location = new Point(x - btnDelete.Width, 14);
            x -= btnDelete.Width + 10;
            btnToggle.Location = new Point(x - btnToggle.Width, 14);
            x -= btnToggle.Width + 10;
            btnRescan.Location = new Point(x - btnRescan.Width, 14);

            // 限制左侧文字区域宽度，避免盖住右下角按钮
            int labelW = Math.Max(120, btnRescan.Left - 12 - 12);
            lblSummary.Size = new Size(labelW, 24);
            lblStatus.Size = new Size(labelW, 20);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (btnBrowse != null) LayoutTop();
            if (btnDelete != null) LayoutBottom();
        }

        private void btnBrowse_Click(object sender, EventArgs e)
        {
            using (FolderPickerForm picker = new FolderPickerForm(txtFolder.Text))
            {
                if (picker.ShowDialog(this) == DialogResult.OK && picker.SelectedPath.Length > 0)
                {
                    txtFolder.Text = picker.SelectedPath;
                    UpdateButtonStates();
                }
            }
        }

        private async void btnBatchRename_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            string folder = txtBatchFolder != null ? txtBatchFolder.Text.Trim() : "";
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                if (!TryPickBatchFolder(out folder)) return;
                txtBatchFolder.Text = folder;
            }
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "所选文件夹不存在。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DocRenameOptions options = new DocRenameOptions();
            options.UsePrefix = chkDocPrefix != null && chkDocPrefix.Checked;
            options.Prefix = txtDocPrefix != null ? txtDocPrefix.Text.Trim() : "";
            options.UseSuffix = chkDocSuffix != null && chkDocSuffix.Checked;
            options.Suffix = txtDocSuffix != null ? txtDocSuffix.Text.Trim() : "";
            options.UseDate = chkDocUseDate != null && chkDocUseDate.Checked;
            options.UseFolderName = chkDocFolder != null && chkDocFolder.Checked;
            options.UseNumber = chkDocNumber != null && chkDocNumber.Checked;
            if (options.UsePrefix && DocumentBatchRenamer.SanitizeTitle(options.Prefix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“前缀”，请输入有效的前缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtDocPrefix != null) txtDocPrefix.FocusInput();
                return;
            }
            if (options.UseSuffix && DocumentBatchRenamer.SanitizeTitle(options.Suffix).Length == 0)
            {
                MessageBox.Show(this, "已勾选“后缀”，请输入有效的后缀内容。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (txtDocSuffix != null) txtDocSuffix.FocusInput();
                return;
            }

            batchBusy = true;
            batchCts = new CancellationTokenSource();
            CancellationToken ct = batchCts.Token;
            progressBar.Value = 0;
            batchProgress.Value = 0;
            lblSummary.Text = "正在查找文档并读取文档标题…";
            lblStatus.Text = "正在查找文档…";
            lblBatchStatus.Text = "正在查找文档并读取文档标题，请稍候…";
            UpdateButtonStates();
            try
            {
                bool includeSub = true; // 已移除“包含子文件夹”选项，沿用原默认行为：包含子文件夹
                Progress<string> status = new Progress<string>(delegate(string s) { lblStatus.Text = s; lblBatchStatus.Text = s; });
                Progress<int> progress = new Progress<int>(delegate(int v)
                {
                    int pv = Math.Max(0, Math.Min(100, v));
                    progressBar.Value = pv;
                    batchProgress.Value = pv;
                });
                BatchPlan plan = await Task.Run(delegate { return DocumentBatchRenamer.BuildPlan(folder, includeSub, options, status, progress, ct); });
                if (ct.IsCancellationRequested)
                {
                    lblStatus.Text = "已取消批量重命名。";
                    lblBatchStatus.Text = "已取消批量重命名。";
                    batchProgress.Value = 0;
                    return;
                }

                if (plan.TotalDocuments == 0)
                {
                    progressBar.Value = 100;
                    batchProgress.Value = 100;
                    lblSummary.Text = "未找到可重命名的文档。";
                    lblStatus.Text = "未找到支持的文档文件。";
                    lblBatchStatus.Text = "未找到支持的文档文件。";
                    MessageBox.Show(this, "该文件夹中没有找到可识别的文档文件。\n\n支持：Word（.docx/.doc）、Excel（.xlsx/.xls）、PowerPoint（.pptx/.ppt）、PDF、TXT、Markdown、RTF、ODT 等。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                progressBar.Value = 100;
                batchProgress.Value = 100;
                PopulateBatchPreview(plan);
                lblSummary.Text = string.Format("文档标题识别完成：共 {0} 个文档，可重命名 {1} 个，跳过 {2} 个。", plan.TotalDocuments, plan.RenamableCount, plan.SkippedCount);
                lblBatchStatus.Text = string.Format("文档标题识别完成：共 {0} 个文档，可重命名 {1} 个，跳过 {2} 个。请勾选需要重命名的文档，再点击右下角“确认重命名”。",
                    plan.TotalDocuments, plan.RenamableCount, plan.SkippedCount);
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = "已取消批量重命名。";
                lblBatchStatus.Text = "已取消批量重命名。";
                lblSummary.Text = "批量重命名已取消。";
                progressBar.Value = 0;
                batchProgress.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblStatus.Text = "批量重命名出错";
                lblBatchStatus.Text = "批量重命名出错";
            }
            finally
            {
                if (batchCts != null)
                {
                    batchCts.Dispose();
                    batchCts = null;
                }
                batchBusy = false;
                UpdateButtonStates();
            }
        }

        private async void btnBatchConfirm_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy) return;
            List<DocRenameItem> selected = GetSelectedBatchItems();
            if (selected.Count == 0)
            {
                MessageBox.Show(this, "请至少勾选一个需要重命名的文档。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            BatchPlan plan = currentBatchPlan;

            batchBusy = true;
            batchCts = new CancellationTokenSource();
            lblBatchStatus.Text = "正在批量重命名文档，请稍候…";
            UpdateButtonStates();
            try
            {
                BatchRenameResult res = await Task.Run(delegate { return DocumentBatchRenamer.Execute(selected); });
                ApplyBatchRenameResult(res, plan);
                if (res.Success)
                {
                    ClearBatchPreview();
                    batchProgress.Value = 100;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "批量重命名出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblBatchStatus.Text = "批量重命名出错";
            }
            finally
            {
                if (batchCts != null)
                {
                    batchCts.Dispose();
                    batchCts = null;
                }
                batchBusy = false;
                UpdateButtonStates();
            }
        }

        private void ApplyBatchRenameResult(BatchRenameResult res, BatchPlan plan)
        {
            if (!res.Success)
            {
                lblStatus.Text = "批量重命名失败。";
                lblBatchStatus.Text = "批量重命名失败。";
                MessageBox.Show(this, "批量重命名失败：\r\n" + res.Error, "批量重命名", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            int n = res.Renamed.Count;
            lblStatus.Text = string.Format("批量重命名完成：成功重命名 {0} 个文档。", n);
            lblBatchStatus.Text = lblStatus.Text;
            MessageBox.Show(this, string.Format("批量重命名完成，共重命名 {0} 个文档。", n), "批量重命名", MessageBoxButtons.OK, MessageBoxIcon.Information);

            // 如果当前重复文件列表包含了被重命名的文件，同步更新列表与推荐结果
            if (n > 0 && scanRoot.Length > 0 && allEntries.Count > 0)
            {
                Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, string> kv in res.Renamed) map[kv.Key] = kv.Value;
                bool changed = false;
                foreach (FileEntry fe in allEntries)
                {
                    string newPath;
                    if (map.TryGetValue(fe.FullPath, out newPath))
                    {
                        fe.FullPath = newPath;
                        fe.Name = Path.GetFileName(newPath);
                        changed = true;
                    }
                }
                if (changed)
                {
                    foreach (DupGroup g in currentGroups) DuplicateScanner.RefreshGroupKeep(g);
                    try
                    {
                        if (Directory.Exists(scanRoot))
                            currentFolders = DuplicateScanner.ComputeFolderRecommendations(scanRoot, allEntries, currentGroups);
                    }
                    catch { }
                    PopulateFileGrid();
                    PopulateFolderGrid();
                    UpdateSummary();
                    UpdateButtonStates();
                }
            }
        }

        private void SetScanning(bool busy)
        {
            scanning = busy;
            UpdateButtonStates();
        }

        private void UpdateButtonStates()
        {
            bool hasFolder = txtFolder != null && txtFolder.Text.Trim().Length > 0 && Directory.Exists(txtFolder.Text.Trim());
            bool hasEmptyFolder = txtEmptyFolder != null && txtEmptyFolder.Text.Trim().Length > 0 && Directory.Exists(txtEmptyFolder.Text.Trim());
            bool hasBatchFolder = txtBatchFolder != null && txtBatchFolder.Text.Trim().Length > 0 && Directory.Exists(txtBatchFolder.Text.Trim());
            bool hasImageFolder = txtImageFolder != null && txtImageFolder.Text.Trim().Length > 0 && Directory.Exists(txtImageFolder.Text.Trim());
            bool hasDocModifyFolder = txtDocModifyFolder != null && txtDocModifyFolder.Text.Trim().Length > 0 && Directory.Exists(txtDocModifyFolder.Text.Trim());
            bool busy = scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy;
            bool hasAudioFolder = txtAudioFolder != null && txtAudioFolder.Text.Trim().Length > 0 && Directory.Exists(txtAudioFolder.Text.Trim());
            if (btnBrowse != null) btnBrowse.Enabled = !busy;
            if (btnScan != null) btnScan.Enabled = !busy;
            if (btnScan != null) btnScan.Text = scanning ? "正在扫描…" : "开始扫描";
            if (btnBatchPick != null) btnBatchPick.Enabled = !busy;
            if (btnBatchRename != null) btnBatchRename.Enabled = !busy;
            if (btnBatchCancel != null) btnBatchCancel.Enabled = batchBusy && !scanning && !docModifyBusy && !imageBusy && !audioBusy && !emptyBusy;
            if (btnBatchRescan != null) btnBatchRescan.Enabled = !busy && hasBatchFolder;
            if (btnBatchDiscard != null) btnBatchDiscard.Enabled = !busy && dgvBatchPreview != null && dgvBatchPreview.Rows.Count > 0;
            if (btnBatchConfirm != null) btnBatchConfirm.Enabled = !busy && dgvBatchPreview != null && dgvBatchPreview.Rows.Count > 0;
            if (chkDocPrefix != null) chkDocPrefix.Enabled = !busy;
            if (txtDocPrefix != null) txtDocPrefix.Enabled = !busy && chkDocPrefix.Checked;
            if (chkDocSuffix != null) chkDocSuffix.Enabled = !busy;
            if (txtDocSuffix != null) txtDocSuffix.Enabled = !busy && chkDocSuffix.Checked;
            if (chkDocUseDate != null) chkDocUseDate.Enabled = !busy;
            if (chkDocFolder != null) chkDocFolder.Enabled = !busy;
            if (chkDocNumber != null) chkDocNumber.Enabled = !busy;
            if (btnDocModifyPick != null) btnDocModifyPick.Enabled = !busy;
            if (btnDocModifyStart != null) btnDocModifyStart.Enabled = !busy;
            if (btnDocModifyStart != null) btnDocModifyStart.Text = docModifyBusy ? "处理中…" : "开始扫描";
            if (btnDocModifyCancel != null) btnDocModifyCancel.Enabled = docModifyBusy && !scanning && !batchBusy && !imageBusy && !audioBusy && !emptyBusy;
            if (btnDocModifyRescan != null) btnDocModifyRescan.Enabled = !busy && hasDocModifyFolder;
            if (btnDocModifyDiscard != null) btnDocModifyDiscard.Enabled = !busy && dgvDocModifyPreview != null && dgvDocModifyPreview.Rows.Count > 0;
            if (btnDocModifyConfirm != null) btnDocModifyConfirm.Enabled = !busy && currentDocModifyPlan != null && currentDocModifyPlan.ModifiableCount > 0;
            if (txtDocModifyFolder != null) txtDocModifyFolder.Enabled = !busy;
            if (btnImagePick != null) btnImagePick.Enabled = !busy;
            if (btnImageRename != null) btnImageRename.Enabled = !busy;
            if (btnImageCancel != null) btnImageCancel.Enabled = imageBusy && !scanning && !batchBusy && !docModifyBusy && !audioBusy && !emptyBusy;
            if (btnImageRescan != null) btnImageRescan.Enabled = !busy && hasImageFolder;
            if (btnImageDiscard != null) btnImageDiscard.Enabled = !busy && dgvImagePreview != null && dgvImagePreview.Rows.Count > 0;
            if (btnImageConfirm != null) btnImageConfirm.Enabled = !busy && dgvImagePreview != null && dgvImagePreview.Rows.Count > 0;
            if (chkImgPrefix != null) chkImgPrefix.Enabled = !busy;
            if (txtImgPrefix != null) txtImgPrefix.Enabled = !busy && chkImgPrefix.Checked;
            if (chkImgSuffix != null) chkImgSuffix.Enabled = !busy;
            if (txtImgSuffix != null) txtImgSuffix.Enabled = !busy && chkImgSuffix.Checked;
            if (btnAudioPick != null) btnAudioPick.Enabled = !busy;
            if (btnAudioRename != null) btnAudioRename.Enabled = !busy;
            if (btnAudioCancel != null) btnAudioCancel.Enabled = audioBusy && !scanning && !batchBusy && !docModifyBusy && !imageBusy && !emptyBusy;
            if (btnAudioRescan != null) btnAudioRescan.Enabled = !busy && hasAudioFolder;
            if (btnAudioDiscard != null) btnAudioDiscard.Enabled = !busy && dgvAudioPreview != null && dgvAudioPreview.Rows.Count > 0;
            if (btnAudioConfirm != null) btnAudioConfirm.Enabled = !busy && dgvAudioPreview != null && dgvAudioPreview.Rows.Count > 0;
            if (chkAudioPrefix != null) chkAudioPrefix.Enabled = !busy;
            if (txtAudioPrefix != null) txtAudioPrefix.Enabled = !busy && chkAudioPrefix.Checked;
            if (chkAudioSuffix != null) chkAudioSuffix.Enabled = !busy;
            if (txtAudioSuffix != null) txtAudioSuffix.Enabled = !busy && chkAudioSuffix.Checked;
            if (btnEmptyPick != null) btnEmptyPick.Enabled = !busy;
            if (btnEmptyScan != null) btnEmptyScan.Enabled = !busy;
            if (btnEmptyScan != null) btnEmptyScan.Text = emptyBusy ? "处理中…" : "开始扫描";
            if (btnEmptyCancel != null) btnEmptyCancel.Enabled = emptyBusy && !scanning && !batchBusy && !docModifyBusy && !imageBusy && !audioBusy;
            if (btnEmptyRescan != null) btnEmptyRescan.Enabled = !busy && hasEmptyFolder;
            if (btnEmptyToggle != null) btnEmptyToggle.Enabled = !busy && dgvEmpty != null && dgvEmpty.Rows.Count > 0;
            if (btnEmptyDelete != null) btnEmptyDelete.Enabled = !busy && dgvEmpty != null && dgvEmpty.Rows.Count > 0;
            btnRescan.Enabled = !busy && hasFolder;
            btnToggle.Enabled = !busy && ActiveHasRows();
            btnDelete.Enabled = !busy && ActiveHasRows();
        }

        private bool ActiveHasRows()
        {
            return (dgv != null && dgv.Rows.Count > 0) || (dgvFolders != null && dgvFolders.Rows.Count > 0);
        }

        private void btnRescan_Click(object sender, EventArgs e)
        {
            btnScan_Click(sender, e);
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            // 弹出确认对话框：确认后终止当前操作（扫描会恢复到初始状态，批量重命名会停留在当前标签页）
            bool renaming = (batchBusy || imageBusy || audioBusy) && !scanning;
            bool modifyTask = docModifyBusy && !scanning && !batchBusy && !imageBusy && !audioBusy && !emptyBusy;
            bool emptyTask = emptyBusy && !scanning && !batchBusy && !docModifyBusy && !imageBusy && !audioBusy;
            string confirmText;
            if (emptyTask)
                confirmText = "确定要终止当前的空白文件夹扫描或清理操作吗？\n\n确认后将停止正在进行的任务，并停留在当前标签页。";
            else if (modifyTask)
                confirmText = "确定要终止当前的批量修改文档操作吗？\n\n确认后将停止正在进行的处理，并停留在当前标签页。";
            else
                confirmText = renaming
                    ? "确定要终止当前的批量重命名操作吗？\n\n确认后将停止正在进行的处理，并停留在当前标签页。"
                    : "确定要终止当前操作吗？\n\n确认后程序将停止正在进行的任务，并恢复到初始状态。";
            DialogResult r = MessageBox.Show(
                confirmText,
                "终止操作确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes) return;

            if (emptyBusy && !scanning)
            {
                if (emptyCts != null)
                {
                    emptyCts.Cancel();
                    lblEmptyStatus.Text = "正在终止操作，请稍候…";
                }
                return;
            }
            if (batchBusy && !scanning)
            {
                if (batchCts != null)
                {
                    batchCts.Cancel();
                    lblStatus.Text = "正在取消批量重命名操作，请稍候…";
                    lblBatchStatus.Text = "正在取消批量重命名操作，请稍候…";
                }
                return;
            }
            if (imageBusy && !scanning)
            {
                if (imageCts != null)
                {
                    imageCts.Cancel();
                    lblImageStatus.Text = "正在取消批量重命名操作，请稍候…";
                }
                return;
            }
            if (audioBusy && !scanning)
            {
                if (audioCts != null)
                {
                    audioCts.Cancel();
                    lblAudioStatus.Text = "正在取消批量重命名操作，请稍候…";
                }
                return;
            }
            if (docModifyBusy && !scanning)
            {
                if (docModifyCts != null)
                {
                    docModifyCts.Cancel();
                    lblDocModifyStatus.Text = "正在取消批量修改文档操作，请稍候…";
                }
                return;
            }

            resetRequested = true;
            if (scanning)
            {
                if (scanCts != null)
                {
                    scanCts.Cancel();
                    lblStatus.Text = "正在终止操作并恢复初始状态，请稍候…";
                }
            }
            else
            {
                ResetToInitialState();
                lblStatus.Text = "已终止操作，程序已恢复到初始状态。";
                resetRequested = false;
            }
        }

        /// <summary>把程序界面和数据恢复到刚启动时的初始状态。</summary>
        private void ResetToInitialState()
        {
            scanRoot = "";
            allEntries.Clear();
            currentGroups.Clear();
            currentFolders.Clear();
            dgv.Rows.Clear();
            dgvFolders.Rows.Clear();
            txtFolder.Text = "";
            chkSub.Checked = true;
            chkRecycle.Checked = true;
            progressBar.Value = 0;
            if (txtBatchFolder != null) txtBatchFolder.Text = "";
            ClearBatchPreview();
            if (lblBatchStatus != null) lblBatchStatus.Text = "请选择文档文件夹，然后点击“开始命名”。";
            if (batchProgress != null) batchProgress.Value = 0;
            if (chkDocPrefix != null) chkDocPrefix.Checked = false;
            if (txtDocPrefix != null) txtDocPrefix.Text = "";
            if (chkDocSuffix != null) chkDocSuffix.Checked = false;
            if (txtDocSuffix != null) txtDocSuffix.Text = "";
            if (chkDocUseDate != null) chkDocUseDate.Checked = false;
            if (chkDocFolder != null) chkDocFolder.Checked = false;
            if (chkDocNumber != null) chkDocNumber.Checked = false;
            if (txtImageFolder != null) txtImageFolder.Text = "";
            ClearImagePreview();
            if (chkImgUseDate != null) chkImgUseDate.Checked = true;
            if (chkImgUseFolder != null) chkImgUseFolder.Checked = false;
            if (chkImgUseNumber != null) chkImgUseNumber.Checked = true;
            if (chkImgPrefix != null) chkImgPrefix.Checked = false;
            if (txtImgPrefix != null) txtImgPrefix.Text = "";
            if (chkImgSuffix != null) chkImgSuffix.Checked = false;
            if (txtImgSuffix != null) txtImgSuffix.Text = "";
            if (lblImageStatus != null) lblImageStatus.Text = "请选择图片文件夹，然后点击“开始命名”。";
            if (imageProgress != null) imageProgress.Value = 0;
            if (txtAudioFolder != null) txtAudioFolder.Text = "";
            ClearAudioPreview();
            if (chkAudioUseDate != null) chkAudioUseDate.Checked = false;
            if (chkAudioUseFolder != null) chkAudioUseFolder.Checked = false;
            if (chkAudioUseNumber != null) chkAudioUseNumber.Checked = false;
            if (chkAudioPrefix != null) chkAudioPrefix.Checked = false;
            if (txtAudioPrefix != null) txtAudioPrefix.Text = "";
            if (chkAudioSuffix != null) chkAudioSuffix.Checked = false;
            if (txtAudioSuffix != null) txtAudioSuffix.Text = "";
            if (lblAudioStatus != null) lblAudioStatus.Text = "请选择音频文件夹，然后点击“开始命名”。";
            if (audioProgress != null) audioProgress.Value = 0;
            if (txtDocModifyFolder != null) txtDocModifyFolder.Text = "";
            ClearDocModifyPreview();
            if (docModifyProgress != null) docModifyProgress.Value = 0;
            if (lblDocModifyStatus != null) lblDocModifyStatus.Text = "请选择文档文件夹，然后点击“开始扫描”。";
            if (txtEmptyFolder != null) txtEmptyFolder.Text = "";
            ClearEmptyPreview();
            if (lblEmptyStatus != null) lblEmptyStatus.Text = "请选择目标文件夹，然后点击“开始扫描”查找空白文件夹。";
            if (emptyProgress != null) emptyProgress.Value = 0;
            folderHost.Visible = false;
            folderHost.Height = 0;
            lblSummary.Text = "请选择目标文件夹，然后点击“开始扫描”。";
            lblStatus.Text = "就绪";
            SyncScroll(dgv, vScrollFiles, hScrollFiles);
            SyncScroll(dgvFolders, vScrollFolders, hScrollFolders);
            UpdateButtonStates();
        }

        private async void btnScan_Click(object sender, EventArgs e)
        {
            if (scanning) return;
            string folder = txtFolder.Text.Trim();
            if (folder.Length == 0 || !Directory.Exists(folder))
            {
                MessageBox.Show("请先点击“选择文件夹…”选择一个有效的目标文件夹。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SetScanning(true);
            dgv.Rows.Clear();
            dgvFolders.Rows.Clear();
            folderHost.Visible = false;
            folderHost.Height = 0;
            progressBar.Value = 0;
            lblSummary.Text = "正在扫描…（可点击“终止操作”终止扫描）";
            lblStatus.Text = "正在枚举文件…";
            UpdateButtonStates();

            bool includeSub = chkSub.Checked;
            Progress<string> status = new Progress<string>(s => lblStatus.Text = s);
            Progress<int> progress = new Progress<int>(v => { progressBar.Value = Math.Max(0, Math.Min(100, v)); });

            scanCts = new CancellationTokenSource();
            CancellationToken ct = scanCts.Token;
            resetRequested = false;
            try
            {
                ScanResult res = await Task.Run(() => DuplicateScanner.Scan(folder, includeSub, status, progress, ct));
                if (resetRequested)
                {
                    ResetToInitialState();
                    lblStatus.Text = "已终止操作，程序已恢复到初始状态。";
                    return;
                }
                scanRoot = folder;
                allEntries = res.AllFiles;
                currentGroups = res.Groups;
                currentFolders = res.Folders;
                PopulateFileGrid();
                PopulateFolderGrid();
                UpdateSummary();
            }
            catch (OperationCanceledException)
            {
                // 用户确认终止：停止任务并把程序恢复到初始状态
                ResetToInitialState();
                lblStatus.Text = "已终止操作，程序已恢复到初始状态。";
            }
            catch (Exception ex)
            {
                MessageBox.Show("扫描出错：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblStatus.Text = "扫描出错";
            }
            finally
            {
                if (scanCts != null)
                {
                    scanCts.Dispose();
                    scanCts = null;
                }
                SetScanning(false);
            }
        }

        private void PopulateFileGrid()
        {
            dgv.SuspendLayout();
            dgv.Rows.Clear();
            foreach (DupGroup g in currentGroups)
            {
                foreach (FileEntry f in g.Files)
                {
                    int idx = dgv.Rows.Add();
                    DataGridViewRow row = dgv.Rows[idx];
                    row.Tag = f;
                    row.Cells[ColCheck].Value = f.IsRecommendedDelete;
                    row.Cells[ColAction].Value = f.IsKeep ? "保留" : "建议删除";
                    row.Cells[ColName].Value = f.Name;
                    row.Cells[ColAction].Style.ForeColor = f.IsKeep ? Color.FromArgb(22, 120, 50) : Color.FromArgb(170, 30, 30);
                    row.Cells[ColName].ToolTipText = f.FullPath;
                    row.Cells[ColSize].Value = FormatSize(f.Size);
                    row.Cells[ColTime].Value = f.Modified.ToString("yyyy-MM-dd HH:mm:ss");
                    row.Cells[ColFolder].Value = f.Folder;
                    row.Cells[ColGroup].Value = "#" + g.Id;

                    if (f.IsKeep)
                    {
                        row.Cells[ColCheck].ReadOnly = true;
                        row.DefaultCellStyle.BackColor = Color.FromArgb(232, 247, 235);
                    }
                    else
                    {
                        row.DefaultCellStyle.BackColor = Color.FromArgb(255, 240, 238);
                    }
                }
            }
            dgv.ResumeLayout();
            SyncScroll(dgv, vScrollFiles, hScrollFiles);
        }

        private void PopulateFolderGrid()
        {
            dgvFolders.SuspendLayout();
            dgvFolders.Rows.Clear();
            int recCount = 0;
            foreach (FolderRec fr in currentFolders)
            {
                int idx = dgvFolders.Rows.Add();
                DataGridViewRow row = dgvFolders.Rows[idx];
                row.Tag = fr;
                row.Cells[FColCheck].Value = fr.IsRecommendedDelete;
                row.Cells[FColAction].Value = fr.IsRecommendedDelete ? "建议删除" : "保留";
                row.Cells[FColPath].Value = fr.Path;
                row.Cells[FColPath].ToolTipText = fr.Path;
                row.Cells[FColCount].Value = fr.FileCount;
                row.Cells[FColSize].Value = FormatSize(fr.TotalSize);
                row.Cells[FColTime].Value = fr.Modified == DateTime.MinValue ? "" : fr.Modified.ToString("yyyy-MM-dd HH:mm:ss");
                row.Cells[FColAction].Style.ForeColor = fr.IsRecommendedDelete ? Color.FromArgb(170, 30, 30) : Color.FromArgb(22, 120, 50);

                if (fr.IsRecommendedDelete)
                {
                    recCount++;
                    row.DefaultCellStyle.BackColor = Color.FromArgb(255, 240, 238);
                }
                else
                {
                    row.Cells[FColCheck].ReadOnly = true;
                    row.DefaultCellStyle.BackColor = Color.FromArgb(232, 247, 235);
                }
            }
            dgvFolders.ResumeLayout();
            bool showFolders = currentFolders.Count > 0;
            folderHost.Visible = showFolders;
            folderHost.Height = showFolders ? 190 : 0;
            SyncScroll(dgvFolders, vScrollFolders, hScrollFolders);
        }

        private void dgv_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex != ColCheck) return;
            DataGridViewRow row = dgv.Rows[e.RowIndex];
            FileEntry f = row.Tag as FileEntry;
            if (f == null || f.IsKeep) return;
            bool isChecked = Convert.ToBoolean(row.Cells[ColCheck].Value);
            row.DefaultCellStyle.BackColor = isChecked ? Color.FromArgb(255, 240, 238) : Color.FromArgb(255, 252, 235);
        }

        private void dgvFolders_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex != FColCheck) return;
            DataGridViewRow row = dgvFolders.Rows[e.RowIndex];
            FolderRec fr = row.Tag as FolderRec;
            if (fr == null || !fr.IsRecommendedDelete) return;
            bool isChecked = Convert.ToBoolean(row.Cells[FColCheck].Value);
            row.DefaultCellStyle.BackColor = isChecked ? Color.FromArgb(255, 240, 238) : Color.FromArgb(255, 252, 235);
        }

        private void UpdateSummary()
        {
            int files = dgv.Rows.Count;
            int groups = dgv.Rows.Cast<DataGridViewRow>()
                            .Select(r => r.Cells[ColGroup].Value)
                            .Where(v => v != null)
                            .Distinct()
                            .Count();
            int recommended = 0;
            long reclaim = 0;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                FileEntry f = r.Tag as FileEntry;
                if (f != null && f.IsRecommendedDelete)
                {
                    recommended++;
                    reclaim += f.Size;
                }
            }

            int folderRecs = 0;
            int folderFiles = 0;
            long folderSize = 0;
            foreach (FolderRec fr in currentFolders)
            {
                if (fr.IsRecommendedDelete)
                {
                    folderRecs++;
                    folderFiles += fr.FileCount;
                    folderSize += fr.TotalSize;
                }
            }

            if (files == 0 && folderRecs == 0)
            {
                lblSummary.Text = "未发现内容完全相同的重复文件。";
                return;
            }

            string text;
            if (files == 0)
            {
                text = "未发现重复文件。";
            }
            else
            {
                text = string.Format("共发现 {0} 组重复（{1} 个文件），建议删除 {2} 个，可释放约 {3}。",
                    groups, files, recommended, FormatSize(reclaim));
            }
            if (folderRecs > 0)
            {
                text += string.Format("另建议删除 {0} 个文件夹（{1} 个文件，约 {2}）。", folderRecs, folderFiles, FormatSize(folderSize));
            }
            lblSummary.Text = text;
        }

        private void btnBatchDiscard_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            ClearBatchPreview();
            if (txtBatchFolder != null) txtBatchFolder.Text = "";
            if (batchProgress != null) batchProgress.Value = 0;
            if (chkDocPrefix != null) chkDocPrefix.Checked = false;
            if (txtDocPrefix != null) txtDocPrefix.Text = "";
            if (chkDocSuffix != null) chkDocSuffix.Checked = false;
            if (txtDocSuffix != null) txtDocSuffix.Text = "";
            if (chkDocUseDate != null) chkDocUseDate.Checked = false;
            if (chkDocFolder != null) chkDocFolder.Checked = false;
            if (chkDocNumber != null) chkDocNumber.Checked = false;
            if (lblBatchStatus != null) lblBatchStatus.Text = "已取消批量重命名，请重新选择文档文件夹并点击“开始命名”。";
            UpdateButtonStates();
        }

        private void btnImageDiscard_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            ClearImagePreview();
            if (txtImageFolder != null) txtImageFolder.Text = "";
            if (imageProgress != null) imageProgress.Value = 0;
            if (chkImgUseDate != null) chkImgUseDate.Checked = true;
            if (chkImgUseFolder != null) chkImgUseFolder.Checked = false;
            if (chkImgUseNumber != null) chkImgUseNumber.Checked = true;
            if (chkImgPrefix != null) chkImgPrefix.Checked = false;
            if (txtImgPrefix != null) txtImgPrefix.Text = "";
            if (chkImgSuffix != null) chkImgSuffix.Checked = false;
            if (txtImgSuffix != null) txtImgSuffix.Text = "";
            if (lblImageStatus != null) lblImageStatus.Text = "已取消批量重命名，请重新选择图片文件夹并点击“开始命名”。";
            UpdateButtonStates();
        }

        private void btnAudioDiscard_Click(object sender, EventArgs e)
        {
            if (scanning || batchBusy || docModifyBusy || imageBusy || audioBusy || emptyBusy) return;
            ClearAudioPreview();
            if (txtAudioFolder != null) txtAudioFolder.Text = "";
            if (audioProgress != null) audioProgress.Value = 0;
            if (chkAudioUseDate != null) chkAudioUseDate.Checked = false;
            if (chkAudioUseFolder != null) chkAudioUseFolder.Checked = false;
            if (chkAudioUseNumber != null) chkAudioUseNumber.Checked = false;
            if (chkAudioPrefix != null) chkAudioPrefix.Checked = false;
            if (txtAudioPrefix != null) txtAudioPrefix.Text = "";
            if (chkAudioSuffix != null) chkAudioSuffix.Checked = false;
            if (txtAudioSuffix != null) txtAudioSuffix.Text = "";
            if (lblAudioStatus != null) lblAudioStatus.Text = "已取消批量重命名，请重新选择音频文件夹并点击“开始命名”。";
            UpdateButtonStates();
        }

        private void btnToggle_Click(object sender, EventArgs e)
        {
            // 逻辑：所有可勾选的推荐项都已勾选时，点击则全部取消；否则全部勾选。
            dgv.EndEdit();
            dgvFolders.EndEdit();
            List<DataGridViewRow> fileCands = new List<DataGridViewRow>();
            bool allChecked = true;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                FileEntry f = r.Tag as FileEntry;
                if (f == null || f.IsKeep) continue;
                fileCands.Add(r);
                object v = r.Cells[ColCheck].Value;
                if (!(v is bool && (bool)v)) allChecked = false;
            }
            List<DataGridViewRow> folderCands = new List<DataGridViewRow>();
            foreach (DataGridViewRow r in dgvFolders.Rows)
            {
                FolderRec fr = r.Tag as FolderRec;
                if (fr == null || !fr.IsRecommendedDelete) continue;
                folderCands.Add(r);
                object v = r.Cells[FColCheck].Value;
                if (!(v is bool && (bool)v)) allChecked = false;
            }
            if (fileCands.Count == 0 && folderCands.Count == 0) return;
            bool target = !allChecked;
            foreach (DataGridViewRow r in fileCands) r.Cells[ColCheck].Value = target;
            foreach (DataGridViewRow r in folderCands) r.Cells[FColCheck].Value = target;
            dgv.Refresh();
            dgvFolders.Refresh();
        }

        private void btnDelete_Click(object sender, EventArgs e)
        {
            dgv.EndEdit();
            dgvFolders.EndEdit();

            List<FileEntry> fileTargets = new List<FileEntry>();
            foreach (DataGridViewRow r in dgv.Rows)
            {
                FileEntry f = r.Tag as FileEntry;
                if (f == null || f.IsKeep) continue;
                object v = r.Cells[ColCheck].Value;
                if (v is bool && (bool)v) fileTargets.Add(f);
            }
            List<FolderRec> folderTargets = new List<FolderRec>();
            foreach (DataGridViewRow r in dgvFolders.Rows)
            {
                FolderRec fr = r.Tag as FolderRec;
                if (fr == null || !fr.IsRecommendedDelete) continue;
                object v = r.Cells[FColCheck].Value;
                if (v is bool && (bool)v) folderTargets.Add(fr);
            }

            if (fileTargets.Count == 0 && folderTargets.Count == 0)
            {
                MessageBox.Show("还没有勾选要删除的文件或文件夹。可以点击“选择 / 取消”一键勾选，或手动在表格中勾选。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            bool recycle = chkRecycle.Checked;
            long totalSize = 0;
            foreach (FileEntry f in fileTargets) totalSize += f.Size;
            int folderFileCount = 0;
            long folderSize = 0;
            foreach (FolderRec fr in folderTargets)
            {
                folderSize += fr.TotalSize;
                folderFileCount += fr.FileCount;
            }

            string way = recycle ? "移入回收站（之后仍可从回收站恢复）" : "永久删除（无法恢复）";
            string msg;
            if (folderTargets.Count == 0)
            {
                msg = string.Format("即将把 {0} 个文件{1}，预计释放空间 {2}。\n\n是否确认继续？",
                    fileTargets.Count, way, FormatSize(totalSize));
            }
            else if (fileTargets.Count == 0)
            {
                msg = string.Format("即将把 {0} 个文件夹（共 {1} 个文件，约 {2}）{3}。\n\n是否确认继续？",
                    folderTargets.Count, folderFileCount, FormatSize(folderSize), way);
            }
            else
            {
                msg = string.Format("即将把 {0} 个文件，以及 {1} 个文件夹（共 {2} 个文件，约 {3}）{4}。\n\n是否确认继续？",
                    fileTargets.Count, folderTargets.Count, folderFileCount, FormatSize(folderSize), way);
            }
            MessageBoxIcon icon = recycle ? MessageBoxIcon.Question : MessageBoxIcon.Warning;
            if (MessageBox.Show(msg, "确认删除", MessageBoxButtons.YesNo, icon, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            int okFiles = 0, failFiles = 0, okFolders = 0, failFolders = 0;
            List<string> deletedFiles = new List<string>();
            List<string> deletedDirs = new List<string>();
            foreach (FileEntry f in fileTargets)
            {
                try
                {
                    if (!File.Exists(f.FullPath)) { failFiles++; continue; }
                    if (recycle)
                    {
                        FileSystem.DeleteFile(f.FullPath, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.DoNothing);
                    }
                    else
                    {
                        File.SetAttributes(f.FullPath, FileAttributes.Normal);
                        File.Delete(f.FullPath);
                    }
                    okFiles++;
                    deletedFiles.Add(f.FullPath);
                }
                catch { failFiles++; }
            }
            foreach (FolderRec fr in folderTargets)
            {
                try
                {
                    if (!Directory.Exists(fr.Path)) { failFolders++; continue; }
                    if (recycle)
                    {
                        FileSystem.DeleteDirectory(fr.Path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.DoNothing);
                    }
                    else
                    {
                        ClearReadOnly(fr.Path);
                        Directory.Delete(fr.Path, true);
                    }
                    okFolders++;
                    deletedDirs.Add(fr.Path);
                }
                catch { failFolders++; }
            }

            AfterDeletion(deletedFiles, deletedDirs);
            long freed = totalSize + folderSize;
            lblStatus.Text = string.Format("删除完成：成功 {0} 个文件、{1} 个文件夹，失败 {2} 项，释放约 {3}。",
                okFiles, okFolders, failFiles + failFolders, FormatSize(freed));
            if (failFiles + failFolders > 0)
            {
                MessageBox.Show(string.Format("有 {0} 项未能删除（可能正被其他程序占用，或没有权限）。", failFiles + failFolders),
                    "部分失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else if (okFiles > 0 || okFolders > 0)
            {
                string done;
                if (okFolders == 0) done = string.Format("已成功删除 {0} 个重复文件，释放约 {1}。", okFiles, FormatSize(totalSize));
                else if (okFiles == 0) done = string.Format("已成功删除 {0} 个重复文件夹（共 {1} 个文件），释放约 {2}。", okFolders, folderFileCount, FormatSize(folderSize));
                else done = string.Format("已成功删除 {0} 个重复文件和 {1} 个重复文件夹，释放约 {2}。", okFiles, okFolders, FormatSize(freed));
                MessageBox.Show(done, "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private static void ClearReadOnly(string dir)
        {
            try
            {
                foreach (string f in Directory.GetFiles(dir, "*", System.IO.SearchOption.AllDirectories))
                {
                    try { File.SetAttributes(f, FileAttributes.Normal); } catch { }
                }
                foreach (string d in Directory.GetDirectories(dir, "*", System.IO.SearchOption.AllDirectories))
                {
                    try { File.SetAttributes(d, FileAttributes.Normal); } catch { }
                }
            }
            catch { }
        }

        private void AfterDeletion(List<string> deletedFiles, List<string> deletedDirs)
        {
            Func<string, bool> isDeleted = delegate(string path)
            {
                if (deletedFiles != null)
                {
                    foreach (string p in deletedFiles)
                    {
                        if (string.Equals(p, path, StringComparison.OrdinalIgnoreCase)) return true;
                    }
                }
                if (deletedDirs != null)
                {
                    foreach (string d in deletedDirs)
                    {
                        string dd = d.TrimEnd('\\');
                        if (string.Equals(path, dd, StringComparison.OrdinalIgnoreCase)) return true;
                        if (path.StartsWith(dd + "\\", StringComparison.OrdinalIgnoreCase)) return true;
                    }
                }
                return false;
            };

            allEntries.RemoveAll(delegate(FileEntry f) { return isDeleted(f.FullPath); });

            for (int i = currentGroups.Count - 1; i >= 0; i--)
            {
                DupGroup g = currentGroups[i];
                g.Files.RemoveAll(delegate(FileEntry f) { return isDeleted(f.FullPath); });
                if (g.Files.Count < 2)
                {
                    currentGroups.RemoveAt(i);
                }
                else
                {
                    DuplicateScanner.RefreshGroupKeep(g);
                }
            }

            currentFolders = DuplicateScanner.ComputeFolderRecommendations(scanRoot, allEntries, currentGroups);
            PopulateFileGrid();
            PopulateFolderGrid();
            UpdateSummary();
            UpdateButtonStates();
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            double kb = bytes / 1024.0;
            if (kb < 1024) return kb.ToString("0.0") + " KB";
            double mb = kb / 1024.0;
            if (mb < 1024) return mb.ToString("0.00") + " MB";
            double gb = mb / 1024.0;
            return gb.ToString("0.00") + " GB";
        }
    }
}
