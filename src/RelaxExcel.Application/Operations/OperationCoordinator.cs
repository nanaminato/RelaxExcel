namespace RelaxExcel.Application.Operations;

public enum OperationKind { Import, Export, Analyze, Optimize, Scan, Batch, CaptureStartup, CaptureStop, Toolbox }

// Owned by one UI synchronization context. A lease spans all phases of a user action.
public sealed class OperationCoordinator
{
    private Lease? current;
    public OperationKind? Active => current?.Kind;
    public event Action<bool>? BusyChanged;
    public Task WhenIdle => current?.Completion.Task ?? Task.CompletedTask;
    public void Cancel() => current?.Cancel();

    public Lease Begin(OperationKind kind, CancellationToken token = default)
    {
        if (current != null) throw new InvalidOperationException($"Already running {current.Kind}.");
        current = new Lease(this, kind, token);
        BusyChanged?.Invoke(true);
        return current;
    }

    public sealed class Lease : IDisposable
    {
        private readonly OperationCoordinator owner;
        private readonly CancellationTokenSource source;
        internal TaskCompletionSource Completion { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public OperationKind Kind { get; }
        public CancellationToken Token { get; }

        internal Lease(OperationCoordinator owner, OperationKind kind, CancellationToken token)
        {
            this.owner = owner;
            Kind = kind;
            source = CancellationTokenSource.CreateLinkedTokenSource(token);
            Token = source.Token;
        }

        internal void Cancel() => source.Cancel();

        // Posted progress must not overwrite a later operation or its final status.
        public IProgress<T> Progress<T>(Action<T> apply) => new Progress<T>(value =>
        {
            if (owner.current == this && !Token.IsCancellationRequested) apply(value);
        });

        public void Dispose()
        {
            if (owner.current != this) return;
            owner.current = null;
            source.Dispose();
            Completion.TrySetResult();
            owner.BusyChanged?.Invoke(false);
        }
    }
}
