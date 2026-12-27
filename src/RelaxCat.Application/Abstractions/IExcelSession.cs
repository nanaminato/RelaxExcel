using RelaxCat.Core.Export;

namespace RelaxCat.Application.Abstractions;

public interface IExcelSession : IExcelTarget
{
    Task Run(Action action, CancellationToken cancellationToken = default);
    void PrepareNewWorkbook(ExportOptions options);
}
