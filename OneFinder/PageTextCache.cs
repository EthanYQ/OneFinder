using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OneFinder
{
    /// <summary>
    /// 页面纯文本缓存：pageId → (lastModifiedTime, 文本块列表)。
    /// 页面未修改时（lastModifiedTime 不变）搜索直接使用缓存，跳过 GetPageContent 这一最耗时的 COM 调用。
    /// 内存 + 磁盘两级：磁盘文件为 %LocalAppData%\OneFinder\pagecache.bin（GZip 压缩）。
    /// </summary>
    internal sealed class PageTextCache
    {
        /// <summary>页面中的一个 &lt;T&gt; 文本元素（已清理为纯文本）及其所在 OE 的 objectID</summary>
        internal sealed record TextBlock(string Text, string? ObjectId);

        private sealed record Entry(string LastModified, TextBlock[] Blocks);

        public static PageTextCache Shared { get; } = new();

        private const uint Magic = 0x4350464F; // "OFPC"
        // 2：修复同一段落中紧邻的 <T> 被跳过，旧缓存需要重建
        private const int FormatVersion = 2;

        private static string FilePath =>
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OneFinder", "pagecache.bin");

        private readonly object _lock = new();
        private Dictionary<string, Entry> _entries = new(StringComparer.Ordinal);
        private bool _dirty;
        private Task? _loadTask;
        private readonly SemaphoreSlim _saveGate = new(1, 1);

        private static void Log(string msg) => OneNoteService.Log($"[PageTextCache] {msg}");

        /// <summary>后台开始加载磁盘缓存（可重复调用，只加载一次）</summary>
        public void StartLoad()
        {
            lock (_lock)
            {
                _loadTask ??= Task.Run(LoadFromDisk);
            }
        }

        /// <summary>等待磁盘缓存加载完成（搜索前调用）</summary>
        public void EnsureLoaded()
        {
            StartLoad();
            try { _loadTask!.Wait(); } catch { }
        }

        public TextBlock[]? TryGet(string pageId, string lastModified)
        {
            if (string.IsNullOrEmpty(lastModified)) return null;
            lock (_lock)
            {
                return _entries.TryGetValue(pageId, out var e) && e.LastModified == lastModified
                    ? e.Blocks
                    : null;
            }
        }

        public void Set(string pageId, string lastModified, TextBlock[] blocks)
        {
            // 没有修改时间就无法判断缓存是否过期，不缓存
            if (string.IsNullOrEmpty(lastModified)) return;
            lock (_lock)
            {
                _entries[pageId] = new Entry(lastModified, blocks);
                _dirty = true;
            }
        }

        public void Remove(string pageId)
        {
            lock (_lock)
            {
                if (_entries.Remove(pageId)) _dirty = true;
            }
        }

        /// <summary>删除不在 liveIds 中的页面（已删除的页面），仅在完整扫描所有笔记本后调用</summary>
        public void Prune(HashSet<string> liveIds)
        {
            lock (_lock)
            {
                var stale = new List<string>();
                foreach (var id in _entries.Keys)
                {
                    if (!liveIds.Contains(id)) stale.Add(id);
                }
                foreach (var id in stale) _entries.Remove(id);
                if (stale.Count > 0) _dirty = true;
            }
        }

        /// <summary>有改动时在后台写入磁盘</summary>
        public Task SaveIfDirtyAsync() => Task.Run(SaveIfDirty);

        /// <summary>有改动时同步写入磁盘（写临时文件再替换，避免半截文件）</summary>
        public void SaveIfDirty()
        {
            _saveGate.Wait();
            try
            {
                KeyValuePair<string, Entry>[] snapshot;
                lock (_lock)
                {
                    if (!_dirty) return;
                    snapshot = new KeyValuePair<string, Entry>[_entries.Count];
                    ((ICollection<KeyValuePair<string, Entry>>)_entries).CopyTo(snapshot, 0);
                    _dirty = false;
                }

                try
                {
                    string path = FilePath;
                    Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                    string tmp = path + ".tmp";

                    using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                    using (var gz = new GZipStream(fs, CompressionLevel.Fastest))
                    using (var w = new BinaryWriter(gz, Encoding.UTF8))
                    {
                        w.Write(Magic);
                        w.Write(FormatVersion);
                        w.Write(snapshot.Length);
                        foreach (var (pageId, entry) in snapshot)
                        {
                            w.Write(pageId);
                            w.Write(entry.LastModified);
                            w.Write(entry.Blocks.Length);
                            foreach (var block in entry.Blocks)
                            {
                                w.Write(block.Text);
                                w.Write(block.ObjectId ?? string.Empty);
                            }
                        }
                    }

                    File.Move(tmp, path, overwrite: true);
                    Log($"saved {snapshot.Length} pages");
                }
                catch (Exception ex)
                {
                    Log($"save failed: {ex.Message}");
                    lock (_lock) { _dirty = true; }
                }
            }
            finally
            {
                _saveGate.Release();
            }
        }

        private void LoadFromDisk()
        {
            string path = FilePath;
            if (!File.Exists(path)) return;

            try
            {
                var loaded = new Dictionary<string, Entry>(StringComparer.Ordinal);
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var gz = new GZipStream(fs, CompressionMode.Decompress))
                using (var r = new BinaryReader(gz, Encoding.UTF8))
                {
                    if (r.ReadUInt32() != Magic || r.ReadInt32() != FormatVersion)
                    {
                        Log("unknown format, ignored");
                        return;
                    }

                    int count = r.ReadInt32();
                    for (int i = 0; i < count; i++)
                    {
                        string pageId = r.ReadString();
                        string lastModified = r.ReadString();
                        int blockCount = r.ReadInt32();
                        var blocks = new TextBlock[blockCount];
                        for (int b = 0; b < blockCount; b++)
                        {
                            string text = r.ReadString();
                            string objectId = r.ReadString();
                            blocks[b] = new TextBlock(text, objectId.Length == 0 ? null : objectId);
                        }
                        loaded[pageId] = new Entry(lastModified, blocks);
                    }
                }

                lock (_lock)
                {
                    // 加载期间若已有新写入（理论上不会，搜索前会等待加载），以新写入为准
                    foreach (var kv in _entries) loaded[kv.Key] = kv.Value;
                    _entries = loaded;
                }
                Log($"loaded {loaded.Count} pages");
            }
            catch (Exception ex)
            {
                Log($"load failed, cache discarded: {ex.Message}");
                try { File.Delete(path); } catch { }
            }
        }
    }
}
