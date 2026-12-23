using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OneFinder
{
    /// <summary>文字中的一段高亮范围</summary>
    public readonly record struct TextRange(int Start, int Length)
    {
        public int End => Start + Length;
    }

    /// <summary>
    /// 一处匹配的上下文片段；高亮位置单独记录，不在文字里插标记（原文可能含方括号）
    /// </summary>
    public sealed record SnippetText(string Text, IReadOnlyList<TextRange> Highlights);

    /// <summary>
    /// 解析后的搜索条件：空格分隔的词必须全部出现在同一页面中；引号内的内容按短语匹配。
    /// </summary>
    public sealed class SearchQuery
    {
        private const StringComparison Comparison = StringComparison.OrdinalIgnoreCase;
        private const int ContextLength = 30;
        private const int MaxWindowCandidates = 100;

        public IReadOnlyList<string> Terms { get; }

        private SearchQuery(IReadOnlyList<string> terms) => Terms = terms;

        /// <summary>
        /// 支持英文引号和中文弯引号。引号没有闭合时（正在输入），其后的内容都算作短语。
        /// 只有引号、没有其他内容时，按原文搜索引号本身。
        /// </summary>
        public static SearchQuery Parse(string query)
        {
            var terms = new List<string>();
            var current = new StringBuilder();
            bool quoted = false;

            void Flush()
            {
                string term = string.Join(' ',
                    current.ToString().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
                current.Clear();
                if (term.Length > 0 && !terms.Contains(term, StringComparer.OrdinalIgnoreCase))
                    terms.Add(term);
            }

            foreach (char ch in query)
            {
                if (ch is '"' or '“' or '”')
                {
                    Flush();
                    quoted = !quoted;
                }
                else if (!quoted && char.IsWhiteSpace(ch))
                {
                    Flush();
                }
                else
                {
                    current.Append(ch);
                }
            }
            Flush();

            if (terms.Count == 0 && !string.IsNullOrWhiteSpace(query)) terms.Add(query.Trim());
            return new SearchQuery(terms);
        }

        /// <summary>所有词都出现在这段文字中</summary>
        public bool AllIn(string text) =>
            Terms.Count > 0 && Terms.All(t => text.Contains(t, Comparison));

        /// <summary>
        /// 所有词都出现在这些文字中（可以分散在不同段落）时，返回含有任意一个词的段落序号；否则返回空列表。
        /// </summary>
        public List<int> Match(IReadOnlyList<string> texts)
        {
            var hits = new List<int>();
            if (Terms.Count == 0) return hits;

            var found = new bool[Terms.Count];
            for (int i = 0; i < texts.Count; i++)
            {
                bool any = false;
                for (int t = 0; t < Terms.Count; t++)
                {
                    // 这一段已算命中、这个词也已找到过：不必再查
                    if (any && found[t]) continue;
                    if (!texts[i].Contains(Terms[t], Comparison)) continue;
                    any = true;
                    found[t] = true;
                }
                if (any) hits.Add(i);
            }

            if (Array.IndexOf(found, false) >= 0) hits.Clear();
            return hits;
        }

        /// <summary>文字中所有词的出现位置，按位置排序，重叠的合并</summary>
        public List<TextRange> FindRanges(string text)
        {
            var all = FindOccurrences(text);
            var merged = new List<TextRange>();
            foreach (var (range, _) in all)
            {
                if (merged.Count > 0 && range.Start < merged[^1].End)
                {
                    var last = merged[^1];
                    merged[^1] = new TextRange(last.Start, Math.Max(last.End, range.End) - last.Start);
                }
                else
                {
                    merged.Add(range);
                }
            }
            return merged;
        }

        /// <summary>
        /// 取匹配处前后各 30 个字符作为片段。一段里有多个词时，选能同时看到最多不同词的位置。
        /// </summary>
        public SnippetText ExtractSnippet(string text)
        {
            var all = FindOccurrences(text);
            if (all.Count == 0) return new SnippetText(text, Array.Empty<TextRange>());

            var best = all[0].Range;
            if (Terms.Count > 1)
            {
                int bestCount = 0;
                foreach (var (range, _) in all.Take(MaxWindowCandidates))
                {
                    int count = all.Where(o => o.Range.Start >= range.Start - ContextLength
                                            && o.Range.End <= range.End + ContextLength)
                                   .Select(o => o.Term).Distinct().Count();
                    if (count > bestCount) { bestCount = count; best = range; }
                    if (count == Terms.Count) break;
                }
            }

            int start = Math.Max(0, best.Start - ContextLength);
            int end = Math.Min(text.Length, best.End + ContextLength);
            string prefix = start > 0 ? "…" : "";
            string suffix = end < text.Length ? "…" : "";

            var highlights = new List<TextRange>();
            foreach (var r in FindRanges(text))
            {
                int s = Math.Max(r.Start, start), e = Math.Min(r.End, end);
                if (e > s) highlights.Add(new TextRange(prefix.Length + s - start, e - s));
            }
            return new SnippetText(prefix + text.Substring(start, end - start) + suffix, highlights);
        }

        private List<(TextRange Range, int Term)> FindOccurrences(string text)
        {
            var all = new List<(TextRange Range, int Term)>();
            for (int t = 0; t < Terms.Count; t++)
            {
                string term = Terms[t];
                for (int i = text.IndexOf(term, Comparison); i >= 0;
                     i = text.IndexOf(term, i + term.Length, Comparison))
                {
                    all.Add((new TextRange(i, term.Length), t));
                }
            }
            all.Sort((a, b) => a.Range.Start != b.Range.Start
                ? a.Range.Start.CompareTo(b.Range.Start)
                : b.Range.Length.CompareTo(a.Range.Length));
            return all;
        }
    }
}
