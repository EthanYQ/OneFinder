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
        private const int MaxWindowCandidates = 100;

        /// <summary>片段两头被截断时，匹配前的上下文占剩余宽度的比例；后文通常更有用，留得多一些</summary>
        private const float LeadingShare = 0.4f;

        /// <summary>匹配前的上下文最多约这么多个汉字宽：窗口很宽时，关键词仍靠近行首，便于往下扫读</summary>
        private const int MaxLeadingChars = 16;

        /// <summary>截断处的这些标点不显示：“…，让” 或 “之后，…” 读起来是多余的</summary>
        private const string EdgePunctuation = "，。、；：！？,.;:!?)）]】}」』”’…";
        private const string SentenceEnds = "。！？；!?;\n";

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
        public List<TextRange> FindRanges(string text) => Merge(FindOccurrences(text));

        private static List<TextRange> Merge(List<(TextRange Range, int Term)> all)
        {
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
        /// 取一段能在 maxWidth 内完整显示的片段，保证看得到关键词，前后都留上下文。
        /// 放得下就用整段；一段里有多个词时，选能同时看到最多不同词的位置。
        /// </summary>
        /// <param name="charWidth">单个字符的显示宽度，与 maxWidth 同单位</param>
        public SnippetText FitSnippet(string text, float maxWidth, Func<char, float> charWidth)
        {
            int first = 0, last = text.Length;
            while (first < last && char.IsWhiteSpace(text[first])) first++;
            while (last > first && char.IsWhiteSpace(text[last - 1])) last--;

            // 从 from 向 to 逐字累加，返回放得下的最远位置
            int Reach(int from, int to, float budget, out float used)
            {
                used = 0;
                int step = to >= from ? 1 : -1, i = from;
                while (i != to)
                {
                    float w = charWidth(text[step > 0 ? i : i - 1]);
                    if (used + w > budget) break;
                    used += w;
                    i += step;
                }
                return i;
            }

            var all = FindOccurrences(text);
            var ranges = Merge(all);
            if (Reach(first, last, maxWidth, out _) == last) return Cut(text, first, last, first, last, ranges);

            float ellipsis = charWidth('…');
            var (start, end) = all.Count == 0
                ? (first, first)
                : BestWindow(all, (from, to) => Reach(from, to, (maxWidth - 2 * ellipsis) * 0.8f, out _) == to);

            // 关键词本身就放不下（很长的短语）：从它的开头显示
            int fit = Reach(start, end, maxWidth - 2 * ellipsis, out float matchWidth);
            if (fit < end) return Cut(text, start, fit, first, last, ranges);

            float room = maxWidth - matchWidth;
            float lead = Math.Min(room * LeadingShare, MaxLeadingChars * charWidth('中'));
            bool wholeHead = Reach(start, first, lead, out float before) == first;
            bool wholeTail = Reach(end, last, room - lead, out float after) == last;

            int from = first;
            if (!wholeHead)
            {
                from = Reach(start, first, (wholeTail ? room - after : lead) - ellipsis, out _);
                from = TidyStart(text, from, start, ranges);
                Reach(start, from, float.MaxValue, out before);
                before += ellipsis;
            }
            int to = last;
            if (!wholeTail)
            {
                to = Reach(end, last, room - before - ellipsis, out _);
                if (to < last) to = TidyEnd(text, to, end, ranges);
            }
            return Cut(text, from, to, first, last, ranges);
        }

        /// <summary>选能同时看到最多不同词的一组相邻匹配；一样多时取最靠前的</summary>
        private (int Start, int End) BestWindow(List<(TextRange Range, int Term)> all, Func<int, int, bool> fits)
        {
            int bestCount = 0;
            var best = (all[0].Range.Start, all[0].Range.End);
            var seen = new HashSet<int>();
            for (int i = 0; i < all.Count && i < MaxWindowCandidates; i++)
            {
                seen.Clear();
                int start = all[i].Range.Start, end = all[i].Range.End;
                seen.Add(all[i].Term);
                for (int j = i + 1; j < all.Count && seen.Count < Terms.Count; j++)
                {
                    if (!fits(start, Math.Max(end, all[j].Range.End))) break;
                    if (seen.Add(all[j].Term)) end = Math.Max(end, all[j].Range.End);
                }
                if (seen.Count > bestCount) { bestCount = seen.Count; best = (start, end); }
                if (bestCount == Terms.Count) break;
            }
            return best;
        }

        /// <summary>开头的截断处：优先从一句话的开头开始，不切开单词、关键词和代理对，不以标点开头</summary>
        private static int TidyStart(string text, int from, int limit, List<TextRange> ranges)
        {
            int halfway = from + (limit - from) / 2;
            int start = from;
            while (start < halfway && !SentenceEnds.Contains(text[start - 1])) start++;

            if (start >= halfway)
            {
                start = from;
                foreach (var r in ranges)
                    if (r.Start < start && r.End > start) start = Math.Min(r.End, limit);
                int word = start;
                while (word < limit && IsLatinWord(text[word - 1]) && IsLatinWord(text[word])) word++;
                if (word <= halfway) start = word;
            }
            while (start < limit && (char.IsWhiteSpace(text[start]) || EdgePunctuation.Contains(text[start])
                                     || char.IsLowSurrogate(text[start]))) start++;
            return start;
        }

        private static int TidyEnd(string text, int to, int limit, List<TextRange> ranges)
        {
            int end = to;
            foreach (var r in ranges)
                if (r.Start < end && r.End > end) end = Math.Max(r.Start, limit);
            int word = end;
            while (word > limit && IsLatinWord(text[word - 1]) && IsLatinWord(text[word])) word--;
            if (word >= limit + (to - limit) / 2) end = word;
            while (end > limit && (char.IsWhiteSpace(text[end - 1]) || EdgePunctuation.Contains(text[end - 1])
                                   || char.IsHighSurrogate(text[end - 1]))) end--;
            return end;
        }

        /// <summary>用空格分隔的文字（英文、数字等）。汉字之间随处可断。</summary>
        private static bool IsLatinWord(char ch) => ch < '\u2E80' && char.IsLetterOrDigit(ch);

        private static SnippetText Cut(string text, int from, int to, int first, int last, List<TextRange> ranges)
        {
            string prefix = from > first ? "…" : "", suffix = to < last ? "…" : "";
            var highlights = new List<TextRange>();
            foreach (var r in ranges)
            {
                int s = Math.Max(r.Start, from), e = Math.Min(r.End, to);
                if (e > s) highlights.Add(new TextRange(prefix.Length + s - from, e - s));
            }

            // 换行和制表符会让一行文字画成多行，换成空格（长度不变，高亮位置不受影响）
            var line = new StringBuilder(prefix).Append(text, from, to - from).Append(suffix);
            for (int i = 0; i < line.Length; i++)
                if (char.IsControl(line[i])) line[i] = ' ';
            return new SnippetText(line.ToString(), highlights);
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
