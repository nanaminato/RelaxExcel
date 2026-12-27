using RelaxExcel.Core.Export;

namespace RelaxExcel.Application.Abstractions;

public interface IExcelSession : IExcelTarget
{
    Task Run(Action action, CancellationToken cancellationToken = default);
    void PrepareNewWorkbook(ExportOptions options);
}
