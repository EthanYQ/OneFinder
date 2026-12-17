using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace OneFinder
{
    /// <summary>
    /// 在专用 STA 线程上序列化所有 OneNote COM 调用
    /// </summary>
    internal sealed class OneNoteScheduler : IDisposable
    {
        private readonly BlockingCollection<Action> _queue = new();
        private readonly ConcurrentQueue<Action> _urgent = new();
        private int _depth; // 当前在 STA 线程上嵌套执行的任务层数（仅 STA 线程读写）
        private readonly Thread _thread;
        private OneNoteService? _service;
        private bool _disposed;

        private static void Log(string msg) => OneNoteService.Log($"[Scheduler] {msg}");

        public OneNoteScheduler()
        {
            _thread = new Thread(ThreadProc)
            {
                Name = "OneNote-STA",
                IsBackground = true,
            };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
            Log("STA thread started");
        }

        public Task<T> Run<T>(Func<OneNoteService, T> func)
        {
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            _queue.Add(Wrap(func, tcs));
            return tcs.Task;
        }

        /// <summary>
        /// 优先执行（用于跳转等用户交互）：放进优先队列，不排在正在进行的长任务（如搜索）后面。
        /// 长任务在每个让出点调用 <see cref="PumpUrgent"/> 时执行；线程空闲时也会立即执行。
        /// </summary>
        public Task<T> RunUrgent<T>(Func<OneNoteService, T> func)
        {
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            _urgent.Enqueue(Wrap(func, tcs));
            try { _queue.Add(PumpUrgent); } // 唤醒空闲的 STA 线程
            catch (InvalidOperationException) { } // 已关闭
            return tcs.Task;
        }

        public Task RunUrgent(Action<OneNoteService> action)
            => RunUrgent<bool>(svc => { action(svc); return true; });

        /// <summary>
        /// 执行优先队列中的任务。只能在 STA 线程上调用（由长任务在让出点调用）。
        /// </summary>
        public void PumpUrgent()
        {
            if (Thread.CurrentThread != _thread) return;
            while (_urgent.TryDequeue(out var action))
                action();
        }

        private Action Wrap<T>(Func<OneNoteService, T> func, TaskCompletionSource<T> tcs) => () =>
        {
            bool nested = _depth > 0;
            _depth++;
            try
            {
                // 嵌套执行时外层任务已持有服务，不再检查 OneNote 进程（避免在外层使用中释放服务）
                if (!nested || _service == null) EnsureService();
                tcs.SetResult(func(_service!));
            }
            catch (OperationCanceledException ex)
            {
                tcs.SetException(ex);
            }
            catch (Exception ex)
            {
                Log($"Run<T> error: {ex.Message}");
                // 在长任务内部执行的优先任务出错时不能释放服务：外层任务还在用它
                if (!nested) InvalidateService();
                tcs.SetException(ex);
            }
            finally
            {
                _depth--;
            }
        };

        public Task Run(Action<OneNoteService> action)
            => Run<bool>(svc => { action(svc); return true; });

        /// <summary>
        /// 立即在 STA 线程上释放 COM 对象（不关闭队列，不影响窗口生命周期）。
        /// 供 OneFinder-ReleaseCOM 信号触发，确保 ONENOTE.EXE 可以干净退出。
        /// </summary>
        public Task ReleaseCom()
        {
            var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            if (_disposed)
            {
                tcs.SetResult(false);
                return tcs.Task;
            }
            _queue.Add(() =>
            {
                Log("ReleaseCom: releasing COM service on STA thread");
                InvalidateService();
                Log("ReleaseCom: done");
                tcs.SetResult(true);
            });
            return tcs.Task;
        }

        private void EnsureService()
        {
            bool running = OneNoteLauncher.IsRunning();

            if (_service != null && !running)
            {
                Log("EnsureService: OneNote not running, invalidating service");
                InvalidateService();
            }

            if (_service == null)
            {
                // OneNote 未运行时不创建 COM 连接：COM 会在后台拉起无界面的 OneNote，
                // 之后用户再打开 OneNote 会无法正常显示。由界面层负责以正常方式启动 OneNote。
                if (!running)
                {
                    Log("EnsureService: OneNote not running, refusing to start it via COM");
                    throw new OneNoteNotRunningException();
                }

                Log("EnsureService: creating new OneNoteService");
                _service = new OneNoteService();
            }
        }

        private void InvalidateService()
        {
            if (_service != null)
            {
                Log("InvalidateService: disposing service");
                try { _service.Dispose(); } catch (Exception ex) { Log($"InvalidateService error: {ex.Message}"); }
                _service = null;
            }
        }

        private void ThreadProc()
        {
            Log("ThreadProc: entering consumer loop");
            foreach (var action in _queue.GetConsumingEnumerable())
            {
                PumpUrgent();
                action();
            }

            // Must release COM object on the same STA thread that created it,
            // so that the COM reference count drops to zero and ONENOTE.EXE can exit.
            Log("ThreadProc: queue completed, releasing service");
            InvalidateService();
            Log("ThreadProc: exiting");
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Log("Dispose: completing queue");
            _queue.CompleteAdding();       // signal STA thread to finish and dispose _service
            _thread.Join(millisecondsTimeout: 5000); // wait long enough for COM release
            Log("Dispose: STA thread joined");
            _queue.Dispose();
        }
    }
}
