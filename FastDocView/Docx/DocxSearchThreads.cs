namespace FastDocView.Docx;

/// <summary>
/// The threads documents are searched on. Not the pool's: a match may hold a thread for seconds, or wait for its turn as long (<see cref="DocxExpressionFind"/>), and a pool with
/// no thread free gives a new one only after some tenths of a second, for which all else the program does would wait. A task gets a thread at once: one that is idle, else a new one,
/// which ends after <see cref="IdleMilliseconds"/> without work.
/// </summary>
internal sealed class DocxSearchThreads : TaskScheduler
{
    public static readonly DocxSearchThreads Shared = new();
    private const int IdleMilliseconds = 10_000;

    [ThreadStatic] private static bool _isOne;
    private readonly Queue<Task> _queue = new();
    private int _idle;

    /// <summary>For a loop over a batch's blocks: as many at once as there are processors.</summary>
    public static readonly ParallelOptions Loop = new() { TaskScheduler = Shared, MaxDegreeOfParallelism = Environment.ProcessorCount };

    public static Task Run(Action work) => Task.Factory.StartNew(work, CancellationToken.None, TaskCreationOptions.DenyChildAttach, Shared);

    protected override void QueueTask(Task task)
    {
        lock (_queue)
        {
            _queue.Enqueue(task);
            if (_queue.Count <= _idle) { Monitor.Pulse(_queue); return; }
            _idle++;      // the new one, until it takes a task
        }
        new Thread(Work) { IsBackground = true, Name = "FastDocView search" }.Start();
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
                    if (!Monitor.Wait(_queue, IdleMilliseconds) && _queue.Count == 0) { _idle--; return; }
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
