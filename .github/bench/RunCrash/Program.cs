// The cases of cases.json in a real WebView2 window: does its page die when the place of a run's first letter is asked?
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

Console.OutputEncoding = System.Text.Encoding.UTF8;
var ui = new Thread(() => { Application.Run(new Probe(args[0])); });
ui.SetApartmentState(ApartmentState.STA);
ui.Start();
ui.Join();

sealed class Probe : Form
{
    public Probe(string casesPath)
    {
        Load += async (_, _) =>
        {
            try { await Run(casesPath); }
            catch (Exception error) { Console.WriteLine("ERROR " + error); Environment.ExitCode = 1; }
            Close();
        };
    }

    async Task Run(string casesPath)
    {
        var cases = JsonDocument.Parse(File.ReadAllText(casesPath)).RootElement;
        // (its files beside the program)
        var environment = await CoreWebView2Environment.CreateAsync(null, Path.Combine(AppContext.BaseDirectory, "webview2-data"));
        int crashes = 0, tried = 0;
        foreach (var font in cases.GetProperty("fonts").EnumerateArray())
            foreach (var pair in cases.GetProperty("arabic").EnumerateArray().Concat(cases.GetProperty("hebrew").EnumerateArray()))
            {
                var how = await Ask(environment, font.GetString()!, pair[0].GetString()!, pair[1].GetString()!);
                tried++;
                if (how == "ok") continue;
                crashes++;
                Console.WriteLine($"{how}  {font}  {pair[0]}|{pair[1]}");
            }
        Console.WriteLine($"RESULT WebView2 {environment.BrowserVersionString}: {crashes} of {tried} cases without an answer");
    }

    async Task<string> Ask(CoreWebView2Environment environment, string font, string first, string second)
    {
        using var view = new WebView2 { Dock = DockStyle.Fill };
        Controls.Add(view);
        await view.EnsureCoreWebView2Async(environment);
        var died = new TaskCompletionSource<string>();
        view.CoreWebView2.ProcessFailed += (_, e) => died.TrySetResult($"CRASH ({e.ProcessFailedKind}, {e.Reason})");
        var loaded = new TaskCompletionSource();
        view.CoreWebView2.NavigationCompleted += (_, _) => loaded.TrySetResult();
        view.CoreWebView2.NavigateToString($"<body style=\"margin:0;font:21px '{font}'\"><p dir=\"rtl\"><span>{first}</span>{second}</p>");
        await Task.WhenAny(loaded.Task, Task.Delay(10000));
        var asked = view.CoreWebView2.ExecuteScriptAsync("(() => { const text = document.querySelector('p').lastChild, range = document.createRange(); range.setStart(text, 0); range.setEnd(text, 1); return range.getClientRects().length })()");
        var done = await Task.WhenAny(asked, died.Task, Task.Delay(8000));
        var how = done == died.Task ? died.Task.Result : done == asked && asked.IsCompletedSuccessfully && int.TryParse(asked.Result, out _) ? "ok"
            : await Task.WhenAny(died.Task, Task.Delay(3000)) == died.Task ? died.Task.Result : "no answer";
        Controls.Remove(view);
        return how;
    }
}
