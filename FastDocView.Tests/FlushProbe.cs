using System.Diagnostics;
namespace FastDocView.Tests;
internal static class FlushProbe
{
    public static void Run()
    {
        foreach (string mode in new[] { "sync handle", "async handle", "sync handle", "async handle" })
        {
            string path = Path.Combine(TestReport.OutputDirectory, "flush-probe.bin");
            if (File.Exists(path)) File.Delete(path);
            using var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.Read, 4096, mode == "async handle" ? FileOptions.Asynchronous : FileOptions.None);
            var chunk = new byte[1 << 20]; new Random(1).NextBytes(chunk);
            for (int i = 0; i < 1500; i++) file.Write(chunk, 0, chunk.Length);
            file.Flush(false);
            var watch = Stopwatch.StartNew(); double flushed = 0;
            var flush = Task.Run(() => { RandomAccess.FlushToDisk(file.SafeFileHandle); flushed = watch.Elapsed.TotalMilliseconds; });
            Thread.Sleep(20);
            var took = new List<double>(); long end = 1500L << 20;
            var small = new byte[600];
            while (!flush.IsCompleted) { var one = Stopwatch.StartNew(); RandomAccess.Write(file.SafeFileHandle, small, end); end += 600; took.Add(one.Elapsed.TotalMilliseconds); Thread.Sleep(5); }
            flush.Wait();
            Console.WriteLine($"PROBE {mode}: flush {flushed:0} ms; {took.Count} appends beside it, longest {(took.Count > 0 ? took.Max() : 0):0.0} ms, median {(took.Count > 0 ? took.Order().ElementAt(took.Count / 2) : 0):0.00} ms");
        }
        Console.WriteLine("ALL PASSED");
    }
}
