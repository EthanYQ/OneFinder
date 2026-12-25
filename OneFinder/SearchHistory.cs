using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

namespace OneFinder
{
    /// <summary>
    /// 最近的搜索关键词（最新的在前），保存在 %LocalAppData%\OneFinder\history.json。
    /// 边输入边搜索会产生很多半截的词，所以只在用户按 Enter、点“搜索”或打开结果时记录。
    /// </summary>
    internal sealed class SearchHistory
    {
        private const int MaxItems = 20;

        private readonly string _path;
        private readonly List<string> _items = new();

        public SearchHistory(string? path = null)
        {
            _path = path ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OneFinder", "history.json");
            try
            {
                if (File.Exists(_path))
                {
                    foreach (var item in JsonSerializer.Deserialize<string[]>(File.ReadAllText(_path)) ?? Array.Empty<string>())
                    {
                        if (!string.IsNullOrWhiteSpace(item) && _items.Count < MaxItems) _items.Add(item);
                    }
                }
            }
            catch { }
        }

        public IReadOnlyList<string> Items => _items;

        public void Add(string query)
        {
            query = query.Trim();
            if (query.Length == 0 || (_items.Count > 0 && _items[0] == query)) return;
            _items.RemoveAll(x => string.Equals(x, query, StringComparison.OrdinalIgnoreCase));
            _items.Insert(0, query);
            if (_items.Count > MaxItems) _items.RemoveRange(MaxItems, _items.Count - MaxItems);
            Save();
        }

        public void Remove(string query)
        {
            if (_items.Remove(query)) Save();
        }

        public void Clear()
        {
            _items.Clear();
            Save();
        }

        private void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
                File.WriteAllText(_path, JsonSerializer.Serialize(_items));
            }
            catch { }
        }
    }
}
