using System.Collections.Concurrent;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

internal sealed class ExcelStaDispatcher
{
    private readonly BlockingCollection<Action> work = new();
    private readonly Thread thread;
    public CancellationToken ActiveCancellation { get; private set; }

    public ExcelStaDispatcher()
    {
        thread = new Thread(() =>
        {
            try { foreach (var action in work.GetConsumingEnumerable()) action(); }
            finally { work.Dispose(); }
        }) { IsBackground = true, Name = "RelaxExcel Excel STA" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    public void VerifyAccess()
    {
        if (Thread.CurrentThread != thread) throw new InvalidOperationException("Excel requires its STA worker.");
    }

    public Task Run(Action action, CancellationToken cancellationToken = default)
    {
        var completion = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        work.Add(() =>
        {
            ActiveCancellation = cancellationToken;
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                action();
                cancellationToken.ThrowIfCancellationRequested();
                completion.SetResult();
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            { completion.SetCanceled(cancellationToken); }
            catch (Exception e) { completion.SetException(e); }
            finally { ActiveCancellation = default; }
        });
        return completion.Task;
    }

    public void Stop(Action cleanup, bool wait)
    {
        work.Add(cleanup);
        work.CompleteAdding();
        if (wait && Thread.CurrentThread != thread) thread.Join(TimeSpan.FromSeconds(2));
    }
}
