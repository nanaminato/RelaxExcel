using RelaxCat.Application.Services;

namespace RelaxCat.Application.Abstractions;

public interface ICaptureProvider : IAsyncDisposable
{
    event Action? UnexpectedExit;
    int? OwnedProcessId { get; }
    Task StartAsync(CaptureOptions options, string stateRoot, CancellationToken token);
}
