using RelaxExcel.Application.Operations;
using RelaxExcel.Application.Services;
using RelaxExcel.Core.Imaging;

namespace RelaxExcel.Core.Tests;

public class OperationTests
{
    [Fact]
    public async Task CancellationKeepsOwnershipUntilCleanup()
    {
        var coordinator = new OperationCoordinator();
        var states = new List<bool>();
        coordinator.BusyChanged += states.Add;
        using var lease = coordinator.Begin(OperationKind.Import);
        var idle = coordinator.WhenIdle;
        coordinator.Cancel();
        Assert.True(lease.Token.IsCancellationRequested);
        Assert.False(idle.IsCompleted);
        Assert.Throws<InvalidOperationException>(() => coordinator.Begin(OperationKind.Export));
        lease.Dispose();
        await idle;
        Assert.Equal(new[] { true, false }, states);
        Assert.Null(coordinator.Active);
    }

    [Fact]
    public async Task ImportCanCancelBeforeApplyingAnIncompleteBatch()
    {
        using var cts = new CancellationTokenSource();
        var service = new ImageImportService(_ => { cts.Cancel(); return new ImageMetadata(12, 12); });
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            service.ImportAsync(["one.png"], false, _ => Assert.Fail("Cancelled batch was applied"), cts.Token));
    }
}
