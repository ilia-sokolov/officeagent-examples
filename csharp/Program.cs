using System.Globalization;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualBasic.FileIO;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;
using OfficeAgent.Excel;
using OfficeAgent.Excel.Calculation;
using OfficeAgent.PowerPoint;
using OfficeAgent.Word;

var task = args.SingleOrDefault();
var (input, output) = task switch
{
    "contract" => ("services-agreement.docx", "reviewed.docx"),
    "compare" => ("agreement-ours.docx", "agreement-redline.docx"),
    "forecast" => ("pricing-model.xlsx", "forecast.xlsx"),
    "chart" => ("quarterly-review.pptx", "from-excel.pptx"),
    "template" => ("quarterly-review.pptx", "client.pptx"),
    "monthly" => ("quarterly-review.pptx", "monthly.pptx"),
    "quotes" => ("quote-template.docx", ""),
    _ => throw new ArgumentException("Choose contract, compare, forecast, chart, monthly, template or quotes.")
};
Directory.SetCurrentDirectory(task!);
Directory.CreateDirectory("out/csharp");
if (task == "quotes")
{
    await Quotes();
    return;
}

using var services = new ServiceCollection().AddWordFormat().AddExcelFormat().AddPowerPointFormat()
    .AddExcelFormulaCalculation().AddOfficeAgent().BuildServiceProvider();
var client = services.GetRequiredService<OfficeAgentClient>();
var bytes = await File.ReadAllBytesAsync(input);
using var source = new MemoryStream(bytes, writable: false);
var file = new StreamHandle(source, input);
var inspection = await client.InspectAsync(file);
var ops = new List<PlanOperation>();
var author = task == "compare" ? "Northwind legal" : "Legal review";

switch (task)
{
    case "contract":
        var term = (await client.FindAsync(file, new FindQuery("thirty days"))).Single();
        var invoice = (await client.FindAsync(file, new FindQuery("each undisputed invoice"))).Single();
        ops.Add(new ChangeTextOp { Target = term.Anchor, With = "forty-five days", Mode = ChangeMode.Tracked });
        ops.Add(new CommentOp { Target = invoice.Anchor, Author = author, Text = "Who approves payment?" });
        break;
    case "compare":
        var comparison = client.CompareDocuments(bytes, await File.ReadAllBytesAsync("agreement-theirs.docx"));
        if (!comparison.IsComplete || comparison.Plan is null)
            throw new InvalidDataException("Review comparison diagnostics before editing.");
        ops.AddRange(comparison.Plan.Operations);
        break;
    case "forecast":
        var sheetId = inspection.Worksheets.Single(s => s.Name == "Pricing").SheetId;
        CellAnchor Cell(string address) => new() { SheetId = sheetId, Address = address };
        ops.Add(new SetCellOp { Target = Cell("B2"), Value = "15" });
        ops.Add(new SetCellOp { Target = Cell("C6"), Value = "Discount 10%" });
        ops.Add(new SetCellOp { Target = Cell("D6"), Formula = "-ROUND(D5*0.1,2)" });
        break;
    case "template":
        Fill("Annual client review", "Contoso Ltd");
        break;
    case "monthly":
        Fill("March management report", "January to March");
        Chart(["Jan", "Feb", "Mar"], [41, 44.5, 47], [40, 45, 50]);
        break;
    case "chart":
        using (var stream = File.OpenRead("results.xlsx"))
        {
            var book = await client.InspectAsync(new StreamHandle(stream, "results.xlsx"));
            var id = book.Worksheets.Single(s => s.Name == "Quarterly").SheetId;
            string Literal(string address)
            {
                var cell = book.Cells.Single(c => c.Anchor.SheetId == id && c.Anchor.Address == address);
                if (!string.IsNullOrEmpty(cell.Formula)) throw new InvalidDataException("Check formula freshness.");
                return cell.DisplayValue ?? throw new InvalidDataException(address);
            }
            if (Literal("A1") != "Quarter" || Literal("B1") != "Revenue" || Literal("C1") != "Target")
                throw new InvalidDataException("Check column order.");
            var rows = Enumerable.Range(2, 4);
            var quarters = rows.Select(r => Literal($"A{r}")).ToArray();
            if (!quarters.SequenceEqual(new[] { "Q1", "Q2", "Q3", "Q4" }))
                throw new InvalidDataException("Check quarter order.");
            double?[] Values(string column) => rows.Select(r =>
            {
                var value = double.Parse(Literal($"{column}{r}"), CultureInfo.InvariantCulture);
                return double.IsFinite(value) ? (double?)value : throw new InvalidDataException(column);
            }).ToArray();
            Chart(quarters, Values("B"), Values("C"));
        }
        break;
}

var plan = new DocumentPlan { Snapshot = inspection.Snapshot, Operations = ops,
    Revision = new RevisionMetadata { Author = author } };
var preview = await client.PreviewAsync(file, plan);
if (!preview.IsValid || ops.Count == 0)
    throw new InvalidDataException(string.Join(", ", preview.Errors.Select(e => e.Message)));
Console.WriteLine($"Validated {preview.Changes.Count} changes.");
using var result = await client.ApplyAsync(file, plan, new ApplyOptions
    { DryRun = false, CalculateFormulas = task == "forecast" });
if (!result.Committed) throw new InvalidDataException("Commit refused.");
if (task == "forecast")
{
    var report = result.Report.Calculation ?? throw new InvalidOperationException();
    if (report.NotCalculatedReason != null || report.CircularReference ||
        report.Cells.Any(c => c.Outcome != FormulaOutcome.Calculated || c.ValueKind == FormulaValueKind.Error))
        throw new InvalidDataException("Incomplete calculation.");
    var total = report.Cells.Single(c => c.Address == "D8").Value;
    if (total != "21438") throw new InvalidDataException(total);
    Console.WriteLine($"Calculated D8 = {total}");
}
await using var destination = File.Open($"out/csharp/{output}", FileMode.CreateNew);
await destination.WriteAsync(result.ToBytes());

void Fill(string title, string subtitle)
{
    foreach (var (tag, text) in new[] { ("slide256/Title 1", title), ("Subtitle 2", subtitle) })
        ops.Add(new FillOp { Target = new StructuralAnchor { Tag = tag }, Value = text, Mode = ChangeMode.Direct });
}

void Chart(string[] labels, double?[] values, double?[] targets)
{
    var chart = inspection.Nodes.Single(n => n.Kind == "chart");
    ops.Add(new SetChartDataOp {
        Target = new NodeAnchor { Kind = "chart", Path = chart.Path }, Categories = labels,
        Series = [new ChartSeries { Name = "Revenue", Values = values },
                  new ChartSeries { Name = "Target", Values = targets }]
    });
}

static async Task Quotes()
{
    var store = new MemoryDocumentProvider("quotes", new MemoryDocumentProviderOptions
        { DefaultChangeMode = ChangeMode.Direct });
    var client = new OfficeAgentClient(new DocumentProviderRegistry([store]), new WordModule());
    var template = store.Add("quote-template.docx", File.ReadAllBytes("quote-template.docx"));
    var row = (await client.DiscoverTemplateAsync(template)).RepeatingRows.Single();
    using var csv = new TextFieldParser("quotes.csv");
    csv.SetDelimiters(",");
    if (string.Join(",", csv.ReadFields()!) != "QuoteNumber,CustomerName,Description,Quantity,UnitPrice")
        throw new InvalidDataException("Check CSV headers.");
    var lines = new List<string[]>();
    while (!csv.EndOfData)
    {
        var line = csv.ReadFields()!;
        if (line.Length != 5 || !System.Text.RegularExpressions.Regex.IsMatch(line[0], @"^Q-[0-9]{4}-[0-9]{4}$"))
            throw new InvalidDataException("Bad quote.");
        lines.Add(line);
    }
    var batch = new TemplateBatchRequest { Items = lines.GroupBy(r => r[0]).Select(group =>
        new TemplateBatchItem {
            OutputName = group.Key + ".docx",
            Binding = new TemplateBinding {
                Values = new Dictionary<string, string?> {
                    ["CustomerName"] = group.Select(r => r[1]).Distinct().Single(),
                    ["QuoteNumber"] = group.Key, ["QuoteDate"] = "14 December 2026", ["ValidUntil"] = "13 January 2027"
                },
                RepeatingTables = [new RepeatingTableBinding {
                    TablePath = row.TablePath, TemplateRowIndex = row.TemplateRowIndex,
                    Records = group.Select(r => (IReadOnlyDictionary<string, string?>)new Dictionary<string, string?>
                        { ["Description"] = r[2], ["Quantity"] = r[3], ["UnitPrice"] = r[4] }).ToArray()
                }]
            }
        }).ToArray() };
    var preview = await client.PreviewTemplateBatchAsync(template, batch);
    if (!preview.IsValid || batch.Items.Any(i => File.Exists("out/csharp/" + i.OutputName)))
        throw new InvalidDataException("Check the quote data and choose a fresh output folder.");
    var result = await client.PopulateTemplateBatchAsync(template, batch, preview.Token);
    if (!result.Committed) throw new InvalidDataException("Quote batch refused.");
    foreach (var item in result.Items)
    {
        using var content = await client.OpenReadAsync(item.Document!);
        await using var target = File.Open("out/csharp/" + item.OutputName, FileMode.CreateNew);
        await content.Stream.CopyToAsync(target);
    }
}
