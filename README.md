# C# data analysis

Requires the .NET 11 SDK. No external packages are required.

From the extracted folder, run

    dotnet run --project DotNetAnalysis.csproj -- "C:\path\Project Dataset.xlsx" "metrics.json"

The output contains dataset aggregates and the 40%, 50% and 60% sizing scenarios used in the workbook. The sizing results are estimates based on the stated assumptions.
