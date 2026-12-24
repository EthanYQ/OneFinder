using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Office.Interop.OneNote;
using Application = Microsoft.Office.Interop.OneNote.Application;

namespace OneFinder
{
    /// <summary>
    /// 搜索中被跳过的范围，用于告诉用户哪些内容没有搜到
    /// </summary>
    public sealed class SearchStats
    {
        public int LockedSections;
        public int FailedPages;
    }

    /// <summary>
    /// 待扫描的页面（来自目录树）
    /// </summary>
    public sealed record PageRef(string NotebookName, string SectionName, string PageName,
        string PageId, string LastModifiedRaw, DateTime LastModified, bool Encrypted);

    /// <summary>
    /// 代表一个匹配到的 OneNote 页面
    /// </summary>
    public class PageResult
    {
        public string NotebookName { get; set; } = string.Empty;
        public string SectionName  { get; set; } = string.Empty;
        public string PageName     { get; set; } = string.Empty;
        public string PageId       { get; set; } = string.Empty;

        /// <summary>
        /// 页面最后修改时间（来自 OneNote Hierarchy XML 的 lastModifiedTime 属性）
        /// </summary>
        public DateTime LastModifiedTime { get; set; }

        /// <summary>命中的文本块，按页面中的顺序；最近修改列表为空</summary>
        internal IReadOnlyList<PageTextCache.TextBlock> Hits { get; init; } = Array.Empty<PageTextCache.TextBlock>();

        /// <summary>产生这个结果的搜索条件，用于生成片段和高亮</summary>
        public SearchQuery? Query { get; init; }

        /// <summary>结果列表先直接显示的匹配数，其余的在“还有 N 处”里展开</summary>
        private const int PreviewMatches = 3;

        /// <summary>收起时显示的匹配数。只多出一处时直接显示：“还有 1 处”同样要占一行</summary>
        public int CollapsedMatches => Hits.Count <= PreviewMatches + 1 ? Hits.Count : PreviewMatches;

        public bool CanExpand => Hits.Count > CollapsedMatches;

        /// <summary>结果列表中是否已展开全部匹配</summary>
        public bool Expanded { get; set; }

        /// <summary>这个页面当前在列表中占的行数：每处匹配一行，能展开时另有一行“还有 N 处 / 收起”</summary>
        public int RowCount => (Expanded ? Hits.Count : CollapsedMatches) + (CanExpand ? 1 : 0);
    }

    /// <summary>
    /// 结果列表中的一行。页面的第一行含标题和第一处匹配，其余匹配各占一行，
    /// 匹配较多的页面最后还有一行“还有 N 处 / 收起”。
    /// </summary>
    public class MatchResult
    {
        public string NotebookName { get; set; } = string.Empty;
        public string SectionName  { get; set; } = string.Empty;
        public string PageName     { get; set; } = string.Empty;
        public string PageId       { get; set; } = string.Empty;

        /// <summary>匹配所在的整段文字；最近修改列表为空</summary>
        public string Text { get; init; } = string.Empty;

        /// <summary>显示的片段：搜索结果在绘制时按 SnippetWidth 从 Text 截取，最近修改列表为预览</summary>
        public string Snippet { get; set; } = string.Empty;

        /// <summary>截取片段时的可用宽度；-1 表示还没有截取</summary>
        public int SnippetWidth { get; set; } = -1;

        /// <summary>片段中的高亮范围；为空表示不高亮（如最近修改列表的预览）</summary>
        public IReadOnlyList<TextRange> Highlights { get; set; } = Array.Empty<TextRange>();

        /// <summary>标题中的高亮范围</summary>
        public IReadOnlyList<TextRange> TitleHighlights { get; set; } = Array.Empty<TextRange>();

        public string? ObjectId { get; set; }

        /// <summary>来源页面；最近修改列表为 null</summary>
        public PageResult? Page { get; set; }

        /// <summary>页面在结果中的序号，同一页面的各行底色一致</summary>
        public int PageOrdinal { get; set; }

        /// <summary>在所属页面的各行中的序号，0 为页面的第一行</summary>
        public int RowInPage { get; init; }

        /// <summary>“还有 N 处 / 收起”这一行</summary>
        public bool IsMore { get; init; }

        /// <summary>不是页面的第一行</summary>
        public bool IsChild => RowInPage > 0;

        public bool Expanded => Page?.Expanded ?? false;

        public int TotalMatches => Page?.Hits.Count ?? 0;

        /// <summary>页面的第一行，且有没显示出来的匹配（或已展开）</summary>
        public bool CanExpand => !IsChild && Page is { CanExpand: true };

        /// <summary>
        /// 页面最后修改时间（用于"最近修改"列表显示；搜索匹配为 DateTime.MinValue）
        /// </summary>
        public DateTime LastModifiedTime { get; set; }

        /// <summary>
        /// 获取用于列表显示的辅助信息：搜索结果显示匹配数，最近修改列表显示相对时间
        /// </summary>
        public string GetSecondaryInfo()
        {
            if (LastModifiedTime != DateTime.MinValue)
                return FormatRelativeTime(LastModifiedTime);
            return TotalMatches > 1 ? Loc.Fmt("MatchCount", TotalMatches) : "";
        }

        public static string FormatRelativeTime(DateTime time)
        {
            DateTime localTime = time.Kind == DateTimeKind.Utc ? time.ToLocalTime() : time;
            TimeSpan diff = DateTime.Now - localTime;

            if (diff.TotalSeconds < 0)
                return Loc.Get("TimeJustNow");
            if (diff.TotalSeconds < 60)
                return Loc.Get("TimeJustNow");
            if (diff.TotalMinutes < 60)
                return Loc.Fmt("TimeMinutesAgo", (int)diff.TotalMinutes);
            if (diff.TotalHours < 24)
                return Loc.Fmt("TimeHoursAgo", (int)diff.TotalHours);
            if (diff.TotalDays < 2 && localTime.Date == DateTime.Now.Date.AddDays(-1))
                return Loc.Fmt("TimeYesterday", localTime.ToString("HH:mm"));
            if (diff.TotalDays < 7)
                return Loc.Fmt("TimeDaysAgo", (int)diff.TotalDays);
            if (localTime.Year == DateTime.Now.Year)
                return localTime.ToString("MM-dd HH:mm");
            return localTime.ToString("yyyy-MM-dd");
        }
    }

    /// <summary>
    /// 封装对 OneNote COM API 的访问，通过 XML 实现全文搜索
    /// </summary>
    public class OneNoteService : IDisposable
    {
        private Application? _app;
        private bool _disposed;

        private static readonly XNamespace NS = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        private static readonly Regex BlockBreakTagRegex = new(@"<(?:br|hr)\s*/?>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex BlockClosingTagRegex = new(@"</(?:p|div|li|tr|td|th|h[1-6])\s*>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex HtmlTagRegex = new(@"<[^>]+>", RegexOptions.Singleline | RegexOptions.Compiled);
        private static readonly Regex HeadingElementNameRegex = new(@"^h[1-6]$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LiteralCDataRegex = new(@"<!\[CDATA\[(.*?)\]\]>", RegexOptions.Singleline | RegexOptions.Compiled);
        private const StringComparison SearchComparison = StringComparison.OrdinalIgnoreCase;

        internal static void Log(string msg)
        {
            try
            {
                var path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OneFinder.log");
                System.IO.File.AppendAllText(path,
                    $"[{DateTime.Now:HH:mm:ss.fff}][tid={System.Threading.Thread.CurrentThread.ManagedThreadId} apt={System.Threading.Thread.CurrentThread.GetApartmentState()}] {msg}{Environment.NewLine}");
            }
            catch { }
        }

        /// <summary>
        /// 解码 OneNote Hierarchy XML 中 name 属性的值。
        /// OneNote 内部会对文件名非法字符做 ^X 转义（如 + → ^M），
        /// 同时 name 中可能含有 HTML 实体或控制字符，需一并处理。
        /// </summary>
        internal static string DecodeOneNoteName(string name)
        {
            if (string.IsNullOrEmpty(name)) return name;

            // 处理 ^X 转义序列（OneNote 文件系统层编码）
            name = name.Replace("^M", "+")       // CR → +
                      .Replace("^/", "/")
                      .Replace("^\\", "\\")
                      .Replace("^:", ":")
                      .Replace("^*", "*")
                      .Replace("^?", "?")
                      .Replace("^\"", "\"")
                      .Replace("^<", "<")
                      .Replace("^>", ">")
                      .Replace("^|", "|");

            // HTML-decode 处理可能的实体编码（&amp;、&#43; 等）
            name = WebUtility.HtmlDecode(name);

            // 替换残留的控制字符为空格
            var sb = new StringBuilder(name.Length);
            foreach (char c in name)
            {
                sb.Append(char.IsControl(c) ? ' ' : c);
            }

            return sb.ToString().Trim();
        }

        public OneNoteService()
        {
            Log("OneNoteService.ctor: creating COM Application...");
            _app = new Application();
            Log("OneNoteService.ctor: COM Application created OK");
        }

        /// <summary>
        /// 获取当前打开的笔记本 ID
        /// </summary>
        public string? GetCurrentNotebookId()
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));

            try
            {
                string? currentPageId = GetCurrentPageId();
                if (string.IsNullOrEmpty(currentPageId)) return null;

                _app.GetHierarchy(null, HierarchyScope.hsPages, out string hierarchyXml);
                var hierarchy = XDocument.Parse(hierarchyXml);
                return FindNotebookIdForPage(hierarchy, currentPageId);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 获取最近修改的页面列表（仅解析 Hierarchy XML，不逐页获取内容，性能极快）
        /// </summary>
        public List<PageResult> GetRecentPages(int maxCount = 100,
            bool currentNotebookOnly = false)
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));

            _app.GetHierarchy(null, HierarchyScope.hsPages, out string hierarchyXml);
            var hierarchy = XDocument.Parse(hierarchyXml);

            string? currentNotebookId = null;
            if (currentNotebookOnly)
            {
                string? currentPageId = GetCurrentPageId();
                currentNotebookId = string.IsNullOrEmpty(currentPageId)
                    ? null
                    : FindNotebookIdForPage(hierarchy, currentPageId);
            }

            var pages = new List<(PageResult Result, DateTime LastModified)>();

            foreach (var pageEl in hierarchy.Descendants(NS + "Page"))
            {
                // 跳过回收站中的页面
                if (pageEl.Attribute("isInRecycleBin")?.Value == "true") continue;

                var sectionEl = pageEl.Parent;
                if (sectionEl == null) continue;

                // 跳过锁定的分区
                if (sectionEl.Attribute("locked")?.Value == "true") continue;
                if (sectionEl.Attribute("isInRecycleBin")?.Value == "true") continue;

                var notebookEl = sectionEl.Parent;
                if (notebookEl == null) continue;

                string nbId = notebookEl.Attribute("ID")?.Value ?? string.Empty;
                string nbName = DecodeOneNoteName(notebookEl.Attribute("name")?.Value ?? Loc.Get("UnnamedNotebook"));

                // 如果限定当前笔记本，则过滤
                if (currentNotebookOnly && !string.IsNullOrEmpty(currentNotebookId)
                    && nbId != currentNotebookId)
                {
                    continue;
                }

                string pageId = pageEl.Attribute("ID")?.Value ?? string.Empty;
                if (string.IsNullOrEmpty(pageId)) continue;

                string pageName = DecodeOneNoteName(pageEl.Attribute("name")?.Value ?? Loc.Get("UnnamedPage"));
                string secName  = DecodeOneNoteName(sectionEl.Attribute("name")?.Value ?? Loc.Get("UnnamedSection"));

                string lastModifiedStr = pageEl.Attribute("lastModifiedTime")?.Value ?? string.Empty;
                DateTime lastModified = DateTime.MinValue;
                if (!string.IsNullOrEmpty(lastModifiedStr))
                {
                    DateTime.TryParse(lastModifiedStr, null,
                        System.Globalization.DateTimeStyles.RoundtripKind, out lastModified);
                }

                pages.Add((new PageResult
                {
                    NotebookName     = nbName,
                    SectionName      = secName,
                    PageName         = pageName,
                    PageId           = pageId,
                    LastModifiedTime = lastModified,
                }, lastModified));
            }

            return pages
                .OrderByDescending(p => p.LastModified)
                .Take(maxCount)
                .Select(p => p.Result)
                .ToList();
        }

        /// <summary>
        /// 提取页面开头文本作为预览（跳过 Title，取正文第一个文本段落）
        /// </summary>
        public string? ExtractPagePreview(string pageId, int maxLength = 120)
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));

            try
            {
                _app.GetPageContent(pageId, out string pageXml,
                    PageInfo.piBasic, XMLSchema.xs2013);

                using var stringReader = new StringReader(pageXml);
                using var xmlReader = XmlReader.Create(stringReader, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    IgnoreComments = true,
                    IgnoreProcessingInstructions = true,
                    IgnoreWhitespace = true,
                });

                int titleDepth = -1;

                while (xmlReader.Read())
                {
                    if (xmlReader.NodeType == XmlNodeType.Element)
                    {
                        if (xmlReader.LocalName == "Title")
                        {
                            titleDepth = xmlReader.Depth;
                            continue;
                        }

                        if (xmlReader.LocalName != "T")
                            continue;

                        // 跳过 Title 内的文本元素
                        if (titleDepth >= 0 && xmlReader.Depth > titleDepth)
                        {
                            xmlReader.Skip();
                            continue;
                        }
                    }
                    else if (xmlReader.NodeType == XmlNodeType.EndElement)
                    {
                        if (xmlReader.LocalName == "Title" && titleDepth >= 0)
                        {
                            titleDepth = -1;
                        }
                        continue;
                    }
                    else
                    {
                        continue;
                    }

                    // 到达此处的是非 Title 内的 <T> 元素
                    string rawText = xmlReader.ReadInnerXml();
                    if (string.IsNullOrWhiteSpace(rawText))
                        continue;

                    string text = BuildSearchableTextMirror(rawText, fastSearch: true);
                    text = NormalizeWhitespace(text);

                    if (string.IsNullOrWhiteSpace(text))
                        continue;

                    // 跳过无意义的占位段落（如仅含 "Def." 的缩写标记）
                    if (text.Equals("Def.", StringComparison.OrdinalIgnoreCase)
                        || text.Equals("Def", StringComparison.OrdinalIgnoreCase)
                        || text.Equals("Content", StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (text.Length > maxLength)
                        text = text.Substring(0, maxLength) + "…";

                    return text;
                }

                return null;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 执行页面搜索（XML 级全文匹配，逐页扫描、不依赖 Windows Search 索引）。
        /// 先扫标题含有全部关键词的页面，再扫其余页面，各自按最后修改时间倒序；每找到一个命中页面就调用 onResult，便于界面实时显示。
        /// 未修改的页面直接使用 PageTextCache 中的文本，跳过 GetPageContent。
        /// </summary>
        public List<PageResult> Search(string query, bool currentNotebookOnly = false,
            Action<PageResult>? onResult = null,
            Action<int, int>? onProgress = null,
            Action<string>? onMessage = null,
            Action? yieldPoint = null,
            SearchStats? stats = null,
            CancellationToken cancellationToken = default)
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));
            if (string.IsNullOrWhiteSpace(query)) return new List<PageResult>();

            var results = new List<PageResult>();
            var parsed = SearchQuery.Parse(query);
            var cache = PageTextCache.Shared;
            cache.EnsureLoaded();

            _app.GetHierarchy(null, HierarchyScope.hsPages, out string hierarchyXml);
            var hierarchy = XDocument.Parse(hierarchyXml);

            string? currentNotebookId = null;
            if (currentNotebookOnly)
            {
                cancellationToken.ThrowIfCancellationRequested();
                string? currentPageId = GetCurrentPageId();
                currentNotebookId = string.IsNullOrEmpty(currentPageId)
                    ? null
                    : FindNotebookIdForPage(hierarchy, currentPageId);

                if (string.IsNullOrEmpty(currentNotebookId))
                {
                    onMessage?.Invoke(Loc.Get("CannotGetCurrentNotebook"));
                    currentNotebookOnly = false;
                }
            }

            // 1. 从目录树收集待扫描页面（最近修改的在前）
            var pages = CollectPages(hierarchy, currentNotebookOnly ? currentNotebookId : null, stats);
            onProgress?.Invoke(0, pages.Count);

            // 2. 标题命中的页面最相关，先扫描它们，结果自然排在前面（稳定排序，组内仍是最近修改的在前）
            pages = pages.OrderByDescending(p => parsed.AllIn(p.PageName)).ToList();

            // 3. 逐页匹配
            for (int i = 0; i < pages.Count; i++)
            {
                // 让出点：先执行用户的跳转等优先请求，再读下一页
                yieldPoint?.Invoke();
                cancellationToken.ThrowIfCancellationRequested();
                var p = pages[i];

                try
                {
                    var blocks = GetPageBlocks(p);

                    var hits = FindHits(blocks, parsed, p.PageName);

                    if (hits.Count > 0)
                    {
                        var result = new PageResult
                        {
                            NotebookName = p.NotebookName,
                            SectionName  = p.SectionName,
                            PageName     = p.PageName,
                            PageId       = p.PageId,
                            Hits         = hits,
                            Query        = parsed,
                        };
                        results.Add(result);
                        onResult?.Invoke(result);
                    }
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    // 跳过读取失败的页面（损坏、权限不足等），计入统计告诉用户
                    if (stats != null) stats.FailedPages++;
                }

                onProgress?.Invoke(i + 1, pages.Count);
            }

            // 完整扫描了所有笔记本时，清理缓存中已不存在的页面
            if (!currentNotebookOnly)
            {
                cache.Prune(new HashSet<string>(pages.Select(p => p.PageId), StringComparer.Ordinal));
            }

            return results;
        }

        /// <summary>
        /// 从目录树收集页面，按最后修改时间倒序。notebookId 为 null 时收集所有笔记本。
        /// 跳过回收站；锁定（加密未解锁）的分区计入 stats.LockedSections。
        /// </summary>
        private List<PageRef> CollectPages(XDocument hierarchy, string? notebookId, SearchStats? stats)
        {
            var pages = new List<PageRef>();
            foreach (var notebook in hierarchy.Descendants(NS + "Notebook"))
            {
                // 跳过回收站笔记本
                if (notebook.Attribute("isInRecycleBin")?.Value == "true") continue;

                string nbId = notebook.Attribute("ID")?.Value ?? string.Empty;
                if (notebookId != null && nbId != notebookId) continue;

                string nbName = DecodeOneNoteName(notebook.Attribute("name")?.Value ?? Loc.Get("UnnamedNotebook"));

                foreach (var section in notebook.Descendants(NS + "Section"))
                {
                    if (section.Attribute("isInRecycleBin")?.Value == "true") continue;
                    if (section.Attribute("locked")?.Value == "true")
                    {
                        if (stats != null) stats.LockedSections++;
                        continue;
                    }

                    string secName = DecodeOneNoteName(section.Attribute("name")?.Value ?? Loc.Get("UnnamedSection"));

                    // 加密分区（已解锁才会走到这里）：可以搜索，但内容不写入缓存
                    bool encrypted = section.Attribute("encrypted")?.Value == "true";

                    foreach (var page in section.Elements(NS + "Page"))
                    {
                        string pageId = page.Attribute("ID")?.Value ?? string.Empty;
                        if (string.IsNullOrEmpty(pageId)) continue;

                        // 跳过回收站中的页面
                        if (page.Attribute("isInRecycleBin")?.Value == "true") continue;

                        string lastModifiedStr = page.Attribute("lastModifiedTime")?.Value ?? string.Empty;
                        DateTime.TryParse(lastModifiedStr, null,
                            System.Globalization.DateTimeStyles.RoundtripKind, out DateTime lastModified);

                        pages.Add(new PageRef(nbName, secName,
                            DecodeOneNoteName(page.Attribute("name")?.Value ?? Loc.Get("UnnamedPage")),
                            pageId, lastModifiedStr, lastModified, encrypted));
                    }
                }
            }

            // 最近修改的页面优先（稳定排序，同一时间保持目录顺序）
            return pages.OrderByDescending(p => p.LastModified).ToList();
        }

        /// <summary>
        /// 取页面的文本块：未修改的页面用缓存，否则读取页面 XML 并写入缓存
        /// </summary>
        private PageTextCache.TextBlock[] GetPageBlocks(PageRef p)
        {
            var cache = PageTextCache.Shared;

            // 加密分区的内容不缓存（磁盘缓存是明文），每次实时读取；清掉旧版本可能留下的缓存
            if (p.Encrypted)
            {
                cache.Remove(p.PageId);
                _app!.GetPageContent(p.PageId, out string encryptedXml, PageInfo.piBasic, XMLSchema.xs2013);
                return ExtractTextBlocks(encryptedXml);
            }

            var blocks = cache.TryGet(p.PageId, p.LastModifiedRaw);
            if (blocks != null) return blocks;

            // piBasic 跳过图片/附件二进制数据，仅保留文本结构
            _app!.GetPageContent(p.PageId, out string pageXml, PageInfo.piBasic, XMLSchema.xs2013);
            blocks = ExtractTextBlocks(pageXml);
            cache.Set(p.PageId, p.LastModifiedRaw, blocks);
            return blocks;
        }

        /// <summary>
        /// 后台预热：列出所有笔记本的页面（最近修改的在前）
        /// </summary>
        public List<PageRef> GetAllPages()
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));
            PageTextCache.Shared.EnsureLoaded();
            _app.GetHierarchy(null, HierarchyScope.hsPages, out string hierarchyXml);
            return CollectPages(XDocument.Parse(hierarchyXml), null, null);
        }

        /// <summary>
        /// 后台预热：从 start 开始把页面文本读进缓存，最多占用 budgetMs 毫秒，返回下一个要处理的序号。
        /// 分段执行，让搜索等其他请求可以插在两段之间。
        /// </summary>
        public int WarmCache(List<PageRef> pages, int start, int budgetMs,
            Action? yieldPoint, CancellationToken cancellationToken)
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));
            var clock = System.Diagnostics.Stopwatch.StartNew();
            int i = start;
            while (i < pages.Count && clock.ElapsedMilliseconds < budgetMs)
            {
                cancellationToken.ThrowIfCancellationRequested();
                yieldPoint?.Invoke();
                if (pages[i].Encrypted)
                {
                    // 加密分区不预热（不缓存），只清掉可能残留的旧缓存
                    PageTextCache.Shared.Remove(pages[i].PageId);
                    i++;
                    continue;
                }
                try { GetPageBlocks(pages[i]); }
                catch (Exception ex) when (ex is not OperationCanceledException) { }
                i++;
            }
            return i;
        }

        /// <summary>预热完成后清理缓存中已删除的页面</summary>
        public void PruneCache(List<PageRef> livePages) =>
            PageTextCache.Shared.Prune(new HashSet<string>(livePages.Select(p => p.PageId), StringComparer.Ordinal));

        /// <summary>
        /// 把页面 XML 中的每个 &lt;T&gt; 元素清理为纯文本，并记录其所在 OE 的 objectID（用于页内导航）
        /// </summary>
        private PageTextCache.TextBlock[] ExtractTextBlocks(string pageXml)
        {
            var blocks = new List<PageTextCache.TextBlock>();

            using var stringReader = new StringReader(pageXml);
            using var xmlReader = XmlReader.Create(stringReader, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = false,
            });

            var oeStack = new Stack<(int Depth, string? ObjectId)>();

            // ReadInnerXml 读完后已经停在下一个节点上，此时不能再 Read()，否则会跳过紧邻的 <T>
            bool onNextNode = false;
            while (onNextNode ? !xmlReader.EOF : xmlReader.Read())
            {
                onNextNode = false;
                switch (xmlReader.NodeType)
                {
                    case XmlNodeType.Element:
                        if (xmlReader.LocalName == "OE")
                        {
                            oeStack.Push((xmlReader.Depth, xmlReader.GetAttribute("objectID")));

                            if (xmlReader.IsEmptyElement)
                            {
                                oeStack.Pop();
                            }

                            continue;
                        }

                        if (xmlReader.LocalName != "T")
                        {
                            continue;
                        }

                        string rawText = xmlReader.ReadInnerXml();
                        onNextNode = true;
                        if (string.IsNullOrWhiteSpace(rawText))
                        {
                            continue;
                        }

                        string text = BuildSearchableTextMirror(rawText, fastSearch: true);
                        if (string.IsNullOrWhiteSpace(text))
                        {
                            continue;
                        }

                        blocks.Add(new PageTextCache.TextBlock(text, GetCurrentObjectId(oeStack)));
                        continue;

                    case XmlNodeType.EndElement:
                        if (xmlReader.LocalName == "OE")
                        {
                            while (oeStack.Count > 0 && oeStack.Peek().Depth >= xmlReader.Depth)
                            {
                                oeStack.Pop();
                            }
                        }

                        break;
                }
            }

            return blocks.ToArray();
        }

        /// <summary>
        /// 页面中命中的文本块；所有词都要在页面（含标题）中出现，否则为空
        /// </summary>
        private static List<PageTextCache.TextBlock> FindHits(PageTextCache.TextBlock[] blocks,
            SearchQuery query, string pageName)
        {
            var hits = query.Match(Array.ConvertAll(blocks, b => b.Text)).ConvertAll(i => blocks[i]);

            // 目录树里的标题命中、页面内容里却没有（标题写法不同等）：仍然算命中，不遗漏
            if (hits.Count == 0 && query.AllIn(pageName))
                hits.Add(new PageTextCache.TextBlock(pageName, null));

            // 标题已在页面行里高亮显示，正文还有匹配时不再单列一处
            if (hits.Count > 1 && string.Equals(hits[0].Text, pageName, StringComparison.Ordinal))
                hits.RemoveAt(0);

            return hits;
        }

        private string BuildSearchableTextMirror(string rawText, bool fastSearch)
        {
            return CleanFragmentToPlainText(rawText, fastSearch);
        }

        private void AppendPlainTextFragment(string fragment, StringBuilder builder, bool fastSearch)
        {
            string plainText = CleanFragmentToPlainText(fragment, fastSearch);
            if (string.IsNullOrWhiteSpace(plainText)) return;

            if (builder.Length > 0 && !char.IsWhiteSpace(builder[builder.Length - 1]) && !char.IsWhiteSpace(plainText[0]))
            {
                builder.Append(' ');
            }

            builder.Append(plainText);
        }

        private string CleanFragmentToPlainText(string text, bool fastSearch)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;

            if (fastSearch)
            {
                return CleanFragmentToPlainTextFast(text);
            }

            text = StripLiteralCDataMarkers(text);
            text = HtmlDecodeRepeatedly(text);

            string parsedText = TryConvertMarkupToPlainText(text);
            if (!string.IsNullOrEmpty(parsedText))
            {
                return NormalizeWhitespace(parsedText);
            }

            text = BlockBreakTagRegex.Replace(text, " ");
            text = BlockClosingTagRegex.Replace(text, " ");
            text = HtmlTagRegex.Replace(text, string.Empty);
            text = HtmlDecodeRepeatedly(text);
            text = StripLiteralCDataMarkers(text);

            return NormalizeWhitespace(text);
        }

        private string CleanFragmentToPlainTextFast(string text)
        {
            if (CanUsePlainTextFastPath(text))
            {
                return NormalizeWhitespace(text);
            }

            if (ContainsLiteralCData(text))
            {
                text = StripLiteralCDataMarkers(text);
            }

            if (ContainsHtmlEntity(text))
            {
                text = HtmlDecodeRepeatedly(text);
            }

            if (LooksLikeMarkup(text))
            {
                text = BlockBreakTagRegex.Replace(text, " ");
                text = BlockClosingTagRegex.Replace(text, " ");
                text = HtmlTagRegex.Replace(text, string.Empty);
            }

            if (ContainsHtmlEntity(text))
            {
                text = HtmlDecodeRepeatedly(text);
            }

            if (ContainsLiteralCData(text))
            {
                text = StripLiteralCDataMarkers(text);
            }

            return NormalizeWhitespace(text);
        }

        private string? GetCurrentObjectId(Stack<(int Depth, string? ObjectId)> oeStack)
        {
            foreach (var (_, objectId) in oeStack)
            {
                if (!string.IsNullOrEmpty(objectId))
                {
                    return objectId;
                }
            }

            return null;
        }

        private bool CanUsePlainTextFastPath(string text)
        {
            return !ContainsCleanupSensitiveSyntax(text);
        }

        private bool ContainsCleanupSensitiveSyntax(string text)
        {
            return LooksLikeMarkup(text)
                || ContainsHtmlEntity(text)
                || ContainsLiteralCData(text);
        }

        private bool LooksLikeMarkup(string text)
        {
            return text.IndexOf('<') >= 0 && text.IndexOf('>') >= 0;
        }

        private bool ContainsHtmlEntity(string text)
        {
            return text.IndexOf('&') >= 0;
        }

        private bool ContainsLiteralCData(string text)
        {
            return text.IndexOf("CDATA", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private string TryConvertMarkupToPlainText(string text)
        {
            if (text.IndexOf('<') < 0 || text.IndexOf('>') < 0) return string.Empty;

            try
            {
                var root = XElement.Parse($"<root>{text}</root>", LoadOptions.PreserveWhitespace);
                var builder = new StringBuilder();
                AppendElementPlainText(root, builder);
                return builder.ToString();
            }
            catch
            {
                return string.Empty;
            }
        }

        private void AppendElementPlainText(XElement element, StringBuilder builder)
        {
            bool isBlockElement = IsBlockLikeElement(element.Name.LocalName);
            if (isBlockElement && builder.Length > 0 && !char.IsWhiteSpace(builder[builder.Length - 1]))
            {
                builder.Append(' ');
            }

            foreach (var node in element.Nodes())
            {
                switch (node)
                {
                    case XCData cdataNode:
                        AppendPlainTextFragment(cdataNode.Value, builder, false);
                        break;
                    case XText textNode:
                        builder.Append(textNode.Value);
                        break;
                    case XElement childElement:
                        AppendElementPlainText(childElement, builder);
                        break;
                }
            }

            if ((isBlockElement || string.Equals(element.Name.LocalName, "br", StringComparison.OrdinalIgnoreCase))
                && builder.Length > 0
                && !char.IsWhiteSpace(builder[builder.Length - 1]))
            {
                builder.Append(' ');
            }
        }

        private bool IsBlockLikeElement(string elementName)
        {
            return elementName.Equals("p", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("div", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("li", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("tr", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("td", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("th", StringComparison.OrdinalIgnoreCase)
                || elementName.Equals("br", StringComparison.OrdinalIgnoreCase)
                || HeadingElementNameRegex.IsMatch(elementName);
        }

        private string StripLiteralCDataMarkers(string text)
        {
            string previous;
            do
            {
                previous = text;
                text = LiteralCDataRegex.Replace(text, "$1");
            }
            while (!string.Equals(previous, text, StringComparison.Ordinal));

            return text.Replace("<![CDATA[", string.Empty)
                       .Replace("]]>", string.Empty);
        }

        private string HtmlDecodeRepeatedly(string text)
        {
            for (int i = 0; i < 3; i++)
            {
                string decoded = WebUtility.HtmlDecode(text);
                if (string.Equals(decoded, text, StringComparison.Ordinal))
                {
                    break;
                }

                text = decoded;
            }

            return text;
        }

        private string NormalizeWhitespace(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;

            var builder = new StringBuilder(text.Length);
            bool seenNonWhitespace = false;
            bool pendingSpace = false;

            foreach (char ch in text)
            {
                if (char.IsWhiteSpace(ch))
                {
                    pendingSpace = seenNonWhitespace;
                    continue;
                }

                if (pendingSpace)
                {
                    builder.Append(' ');
                    pendingSpace = false;
                }

                builder.Append(ch);
                seenNonWhitespace = true;
            }

            return builder.ToString();
        }

        private string? GetCurrentPageId()
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));

            string currentPageId = _app.Windows.CurrentWindow.CurrentPageId;
            return string.IsNullOrEmpty(currentPageId) ? null : currentPageId;
        }

        /// <summary>
        /// 获取当前页面的笔记本 ID
        /// </summary>
        private string? FindNotebookIdForPage(XDocument hierarchy, string pageId)
        {
            foreach (var notebook in hierarchy.Descendants(NS + "Notebook"))
            {
                string notebookId = notebook.Attribute("ID")?.Value ?? string.Empty;
                if (string.IsNullOrEmpty(notebookId)) continue;

                bool containsPage = notebook.Descendants(NS + "Page")
                    .Any(page => string.Equals(page.Attribute("ID")?.Value, pageId, StringComparison.Ordinal));

                if (containsPage)
                {
                    return notebookId;
                }
            }

            return null;
        }

        /// <summary>
        /// 导航到指定的页面及对应的位置
        /// </summary>
        public void NavigateToPage(string pageId, string? objectId = null)
        {
            if (_app == null) throw new ObjectDisposedException(nameof(OneNoteService));

            if (!string.IsNullOrEmpty(objectId))
            {
                try
                {
                    _app.NavigateTo(pageId, objectId);
                    return;
                }
                catch
                {
                }
            }

            _app.NavigateTo(pageId);
        }

        public void Dispose()
        {
            if (!_disposed)
            {
                if (_app != null)
                {
                    Log($"OneNoteService.Dispose: calling FinalReleaseComObject on tid={System.Threading.Thread.CurrentThread.ManagedThreadId} apt={System.Threading.Thread.CurrentThread.GetApartmentState()}");
                    int remaining = System.Runtime.InteropServices.Marshal.FinalReleaseComObject(_app);
                    Log($"OneNoteService.Dispose: FinalReleaseComObject done, remaining={remaining}");
                    _app = null;
                }
                _disposed = true;
            }
            GC.SuppressFinalize(this);
        }
    }
}
