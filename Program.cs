using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;

// Read the supplied Excel worksheet using the .NET base libraries.
// Run: dotnet run --project DotNetAnalysis
// Optional command-line paths are supported for automated runs.
string inputPath;
if (args.Length > 0)
{
    inputPath = args[0];
}
else
{
    Console.Write("Enter the full path to Project Dataset.xlsx: ");
    inputPath = (Console.ReadLine() ?? "").Trim().Trim('"');
}
if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
{
    Console.Error.WriteLine("Dataset file not found. Enter a valid XLSX path.");
    return;
}
inputPath = Path.GetFullPath(inputPath);
string outputPath = args.Length > 1
    ? Path.GetFullPath(args[1])
    : Path.Combine(Path.GetDirectoryName(inputPath)!, "metrics.json");


using var archive = ZipFile.OpenRead(inputPath);
var ns = (XNamespace)"http://schemas.openxmlformats.org/spreadsheetml/2006/main";
XDocument ReadXml(string name)
{
    using var stream = archive.GetEntry(name)?.Open() ?? throw new InvalidDataException(name);
    return XDocument.Load(stream);
}
var shared = archive.GetEntry("xl/sharedStrings.xml") is null
    ? Array.Empty<string>()
    : ReadXml("xl/sharedStrings.xml").Descendants(ns + "si")
        .Select(x => string.Concat(x.Descendants(ns + "t").Select(t => t.Value))).ToArray();
string CellText(XElement cell)
{
    var type = (string?)cell.Attribute("t");
    var value = (string?)cell.Element(ns + "v") ?? "";
    if (type == "s") return shared[int.Parse(value, CultureInfo.InvariantCulture)];
    if (type == "inlineStr") return string.Concat(cell.Descendants(ns + "t").Select(t => t.Value));
    return value;
}
string Column(XElement cell) => new(((string?)cell.Attribute("r") ?? "").TakeWhile(char.IsLetter).ToArray());
var rows = ReadXml("xl/worksheets/sheet1.xml").Descendants(ns + "row")
    .Select(r => r.Elements(ns + "c").ToDictionary(Column, CellText)).ToList();
var headers = rows[0].ToDictionary(k => k.Value, k => k.Key);
var data = rows.Skip(1).Where(r => r.ContainsKey(headers["Record_ID"])).ToList();
string Text(Dictionary<string,string> row, string field) =>
    row.GetValueOrDefault(headers[field], "");
double Number(Dictionary<string,string> row, string field) =>
    double.Parse(Text(row, field), CultureInfo.InvariantCulture);
double Mean(string field) => data.Average(r => Number(r, field));
double Sum(string field) => data.Sum(r => Number(r, field));
double TotalCost(Dictionary<string,string> r) =>
    Number(r,"Monthly_Compute_Cost_INR") + Number(r,"Monthly_Storage_Cost_INR") + Number(r,"Monthly_Network_Cost_INR");
var metrics = new Dictionary<string,object>
{
    ["n"] = data.Count,
    ["latency"] = Mean("P95_Latency_ms"),
    ["availability"] = Mean("Availability_Pct"),
    ["error"] = Mean("Error_Rate_Pct"),
    ["cpu"] = Mean("CPU_Util_Pct"),
    ["memory"] = Mean("Memory_Util_Pct"),
    ["compute"] = Mean("Monthly_Compute_Cost_INR"),
    ["storage"] = Mean("Monthly_Storage_Cost_INR"),
    ["network"] = Mean("Monthly_Network_Cost_INR"),
    ["rpm"] = Mean("Requests_Per_Min"),
    ["instances"] = Mean("Instances"),
    ["deployments"] = Sum("Deployment_Count"),
    ["failed"] = Sum("Failed_Deployments"),
    ["lat150"] = data.Count(r => Number(r,"P95_Latency_ms") > 150),
    ["availbelow"] = data.Count(r => Number(r,"Availability_Pct") < 99.9),
    ["errorabove"] = data.Count(r => Number(r,"Error_Rate_Pct") > 0.5),
    ["cpu50"] = data.Count(r => Number(r,"CPU_Util_Pct") >= 50),
    ["scalein"] = data.Count(r => Text(r,"Scaling_Event") == "Scale-In"),
    ["scaleout"] = data.Count(r => Text(r,"Scaling_Event") == "Scale-Out"),
    ["dupes"] = data.Count - data.Select(r => Text(r,"Record_ID")).Distinct().Count()
};
foreach (var target in new[] {40, 50, 60})
{
    double Replicas(Dictionary<string,string> r) => Math.Clamp(Math.Ceiling(
        Number(r,"Instances") * Math.Max(Number(r,"CPU_Util_Pct"), Number(r,"Memory_Util_Pct")) / target), 2, 6);
    metrics[target.ToString(CultureInfo.InvariantCulture)] = new
    {
        instances = data.Average(Replicas),
        cost = data.Average(r => Number(r,"Monthly_Compute_Cost_INR") * Replicas(r) / Number(r,"Instances")
            + Number(r,"Monthly_Storage_Cost_INR") + Number(r,"Monthly_Network_Cost_INR")),
        cpu = data.Average(r => Number(r,"CPU_Util_Pct") * Number(r,"Instances") / Replicas(r)),
        over70 = data.Count(r => Number(r,"CPU_Util_Pct") * Number(r,"Instances") / Replicas(r) > 70)
    };
}
File.WriteAllText(outputPath, JsonSerializer.Serialize(metrics, new JsonSerializerOptions { WriteIndented = true }));
Console.WriteLine($"Calculated {data.Count} observations.");
