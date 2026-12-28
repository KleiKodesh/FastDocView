namespace FastDocView.Docx;

/// <summary>
/// The threads documents are searched on. Not the pool's: a match may hold a thread for seconds, or wait for its turn as long (<see cref="DocxExpressionFind"/>), and a pool with
/// no thread free gives a new one only after some tenths of a second, for which all else the program does would wait. A task gets a thread at once: one that is idle, else a new one, up to
/// <see cref="Most"/>, which ends after <see cref="IdleMilliseconds"/> without work.
/// </summary>
internal sealed class DocxSearchThreads : TaskScheduler
{
    public static readonly DocxSearchThreads Shared = new();
    private const int IdleMilliseconds = 10_000;

    [ThreadStatic] private static bool _isOne;
    private readonly Queue<Task> _queue = new();
    private int _idle, _threads;
    /// <summary>
    /// The most there are. Threads left at a match without an end cannot be ended, only waited out; with a query typed on over one they would add up
    /// (measured with 4 processors: 129 of them, and an edit took up to 1.6 s where they had a lower priority, 0.24 s where they had not; which of them held it up is not known). Past them a task waits for one whose look is over.
    /// </summary>
    private static readonly int Most = Math.Max(16, 4 * Environment.ProcessorCount);
    internal int ThreadsForTest { get { lock (_queue) return _threads; } }

    /// <summary>For a loop over a batch's blocks: as many at once as there are processors.</summary>
    public static readonly ParallelOptions Loop = new() { TaskScheduler = Shared, MaxDegreeOfParallelism = Environment.ProcessorCount };

    public static Task Run(Action work) => Task.Factory.StartNew(work, CancellationToken.None, TaskCreationOptions.DenyChildAttach, Shared);
    public static Task<T> Run<T>(Func<T> work) => Task.Factory.StartNew(work, CancellationToken.None, TaskCreationOptions.DenyChildAttach, Shared);

    /// <summary>
    /// Until it is disposed of, on the same thread: once <paramref name="stop"/> is asked the thread goes on below the normal priority. What nobody waits for any more may work on to
    /// its look's end (<see cref="DocxExpressionFind"/>), and all else the machine does comes first; a search that is waited for has the priority of any other work.
    /// </summary>
    public readonly struct LowOnceStopped(CancellationToken stop) : IDisposable
    {
        private readonly CancellationTokenRegistration _asked = stop.Register(static thread => ((Thread)thread!).Priority = ThreadPriority.BelowNormal, Thread.CurrentThread);
        public void Dispose()
        {
            _asked.Dispose();      // (a callback under way is over then)
            Thread.CurrentThread.Priority = ThreadPriority.Normal;
        }
    }

    protected override void QueueTask(Task task)
    {
        lock (_queue)
        {
            _queue.Enqueue(task);
            if (_queue.Count <= _idle) { Monitor.Pulse(_queue); return; }
            if (_threads >= Most) return;      // the next one that is done takes it
            _threads++;
            _idle++;      // the new one, until it takes a task
        }
        try { new Thread(Work) { IsBackground = true, Name = "FastDocView search" }.Start(); }
        catch { lock (_queue) { _idle--; _threads--; } throw; }
    }

    private void Work()
    {
        _isOne = true;
        while (true)
        {
            Task task;
            lock (_queue)
            {
                while (_queue.Count == 0)
                    if (!Monitor.Wait(_queue, IdleMilliseconds) && _queue.Count == 0) { _idle--; _threads--; return; }
                task = _queue.Dequeue();
                _idle--;
            }
            TryExecuteTask(task);
            lock (_queue) _idle++;
        }
    }

    protected override bool TryExecuteTaskInline(Task task, bool taskWasPreviouslyQueued) => _isOne && TryExecuteTask(task);
    protected override IEnumerable<Task> GetScheduledTasks() { lock (_queue) return _queue.ToArray(); }
}
