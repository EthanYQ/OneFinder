using System;
using System.IO;
using System.Net.Http;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace OneFinder
{
    /// <summary>
    /// 新版本检测：最新版本比当前版本高出 5 个中版本才提醒（2.1.0 → 2.6.0）。
    /// 只负责判断和记录，什么时候联网、怎么显示由界面决定（见 UpdateLink.cs）。
    /// 查到的版本保存在 %LocalAppData%\OneFinder\update.json，下次启动不联网就能显示。
    /// </summary>
    internal sealed class UpdateChecker
    {
        public const string DownloadPage = "https://github.com/EthanYQ/OneFinder/releases/latest";
        private const string LatestReleaseApi = "https://api.github.com/repos/EthanYQ/OneFinder/releases/latest";

        private const int MinorVersionsBehind = 5;
        private static readonly TimeSpan CheckInterval = TimeSpan.FromDays(7);
        private static readonly TimeSpan RetryInterval = TimeSpan.FromDays(1); // 没查成（断网、被限流）

        /// <param name="HiddenOn">这一天（本地日期）搜索过，不再显示</param>
        private sealed record State(DateTime NextCheckUtc, string? LatestVersion, DateOnly HiddenOn);

        private readonly Func<CancellationToken, Task<string>> _fetch;
        private readonly Func<DateTime> _now;
        private readonly string _path;
        private readonly object _lock = new(); // 联网检查在后台线程，其余在界面线程
        private State _state = new(DateTime.MinValue, null, DateOnly.MinValue);

        public Version Current { get; }

        /// <param name="now">本地时间</param>
        public UpdateChecker(string currentVersion, Func<CancellationToken, Task<string>>? fetch = null,
            string? path = null, Func<DateTime>? now = null)
        {
            Current = ParseVersion(currentVersion) ?? new Version(int.MaxValue, 0); // 认不出自己的版本就不提醒
            _fetch = fetch ?? FetchLatestReleaseAsync;
            _now = now ?? (() => DateTime.Now);
            _path = path ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OneFinder", "update.json");
            try
            {
                if (File.Exists(_path))
                    _state = JsonSerializer.Deserialize<State>(File.ReadAllText(_path)) ?? _state;
            }
            catch { }
        }

        private DateOnly Today => DateOnly.FromDateTime(_now());

        /// <summary>该显示“功能更新”：已知的最新版本高出 5 个中版本或换了大版本，而且今天还没搜索过</summary>
        public bool ShouldShow
        {
            get
            {
                var state = _state;
                return state.HiddenOn != Today
                    && ParseVersion(state.LatestVersion) is { } latest
                    && (latest.Major > Current.Major
                        || (latest.Major == Current.Major && latest.Minor - Current.Minor >= MinorVersionsBehind));
            }
        }

        /// <summary>开始搜索时调用：今天不再显示。每天只在第一次搜索时写一次文件，而且在后台线程写</summary>
        public void HideToday()
        {
            var today = Today;
            if (_state.HiddenOn == today) return;
            lock (_lock) _state = _state with { HiddenOn = today };
            Task.Run(Save);
        }

        /// <summary>到了该联网的时间。系统时钟被调回过去时也算到时间，不会一直等下去</summary>
        public bool IsCheckDue
        {
            get
            {
                var wait = _state.NextCheckUtc - _now().ToUniversalTime();
                return wait <= TimeSpan.Zero || wait > CheckInterval;
            }
        }

        /// <summary>联网查一次最新版本并记下来。没查成时保留上次的结果，隔天再试</summary>
        public async Task CheckAsync(CancellationToken token)
        {
            string? latest = null;
            try
            {
                using var json = JsonDocument.Parse(await _fetch(token).ConfigureAwait(false));
                latest = ParseVersion(json.RootElement.GetProperty("tag_name").GetString())?.ToString();
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested) return; // 窗口关闭，不算失败
                OneNoteService.Log($"[Update] check failed: {ex.Message}");
            }

            var next = _now().ToUniversalTime() + (latest == null ? RetryInterval : CheckInterval);
            lock (_lock)
                _state = _state with { NextCheckUtc = next, LatestVersion = latest ?? _state.LatestVersion };
            Save();
        }

        private void Save()
        {
            lock (_lock)
            {
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
                    File.WriteAllText(_path, JsonSerializer.Serialize(_state));
                }
                catch { }
            }
        }

        /// <summary>解析 "v2.6.0"、"2.6.0+提交哈希" 等写法</summary>
        private static Version? ParseVersion(string? text)
        {
            if (text == null) return null;
            text = text.Trim().TrimStart('v', 'V').Split('-', '+')[0];
            return Version.TryParse(text, out var version) ? version : null;
        }

        /// <summary>GitHub 的 latest 不包括草稿和预发布版</summary>
        private static async Task<string> FetchLatestReleaseAsync(CancellationToken token)
        {
            using var http = new HttpClient
            {
                Timeout = TimeSpan.FromSeconds(15),
                MaxResponseContentBufferSize = 1024 * 1024,
            };
            http.DefaultRequestHeaders.UserAgent.ParseAdd("OneFinder"); // GitHub 要求有 User-Agent
            return await http.GetStringAsync(LatestReleaseApi, token).ConfigureAwait(false);
        }
    }
}
