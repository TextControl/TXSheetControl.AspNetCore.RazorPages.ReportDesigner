using System.Text.Json;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using TXTextControl.TXSheetControl.AspNetCore;
using TXTextControl.TXSheetControl.Server;

namespace TXSheetControl.Razor.ReportDesigner.Pages;
[RequestSizeLimit(10 * 1024 * 1024)]
public sealed class IndexModel(IWebHostEnvironment environment) : PageModel
{
    static readonly SemaphoreSlim Gate = new(1, 1);
    string License => System.IO.File.ReadAllText(Path.Combine(environment.ContentRootPath, "tx-sheet-control.license"));

    string TemplatePath => Path.Combine(environment.ContentRootPath, "App_Data", "report-template.txwb");
    public TXSheetControlOptions Options => new()
    {
        License = License,
        Theme = "light",
        Locale = "en-US",
        Ribbon = new
        {
            layout = "compact"
        }
    };

    public async Task OnGetAsync()
    {
        await Gate.WaitAsync();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(TemplatePath)!);
            if (!System.IO.File.Exists(TemplatePath))
                System.IO.File.Copy(Path.Combine(environment.WebRootPath, "report-template.txwb"), TemplatePath);
        }
        finally
        {
            Gate.Release();
        }
    }

    public async Task<IActionResult> OnGetTemplateAsync()
    {
        await Gate.WaitAsync();
        try
        {
            Response.Headers.CacheControl = "no-store";
            return File(await System.IO.File.ReadAllBytesAsync(TemplatePath), "application/octet-stream");
        }
        finally
        {
            Gate.Release();
        }
    }

    async Task<byte[]> ReadAsync()
    {
        if (Request.ContentType != "application/octet-stream" || Request.ContentLength is null or <= 0 or > 10485760)
            throw new InvalidOperationException("Expected a template up to 10 MB.");
        using var memory = new MemoryStream();
        await Request.Body.CopyToAsync(memory, HttpContext.RequestAborted);
        return memory.ToArray();
    }

    public async Task<IActionResult> OnPostSaveAsync()
    {
        try
        {
            await using var control = new ServerSheetControl(new() { License = License });
            await control.LoadAsync(await ReadAsync(), StreamType.InternalWorkbookFormat);
            var bytes = await control.SaveAsync(StreamType.InternalWorkbookFormat);
            await Gate.WaitAsync();
            try
            {
                var temporary = TemplatePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    await System.IO.File.WriteAllBytesAsync(temporary, bytes);
                    System.IO.File.Move(temporary, TemplatePath, true);
                }
                finally
                {
                    if (System.IO.File.Exists(temporary))
                        System.IO.File.Delete(temporary);
                }
            }
            finally
            {
                Gate.Release();
            }

            return new JsonResult(new { saved = true });
        }
        catch (Exception)
        {
            return BadRequest("The template could not be saved.");
        }
    }

    public async Task<IActionResult> OnPostPreviewAsync()
    {
        try
        {
            await using var control = new ServerSheetControl(new() { License = License, Locale = "en-US" });
            await control.LoadAsync(await ReadAsync(), StreamType.InternalWorkbookFormat);
            var metadata = await control.Workbook.GetMailMergeAsync();
            if (metadata.ValueKind == JsonValueKind.Null)
                return BadRequest("Configure the merge fields and repeating block first.");
            var template = await control.Workbook.CreateMailMergeTemplateAsync();
            using var data = JsonDocument.Parse(await System.IO.File.ReadAllTextAsync(Path.Combine(environment.ContentRootPath, "report-data.json")));
            await using var report = await template.MergeAsync(data.RootElement);
            if (report.Metadata.GetProperty("formulaErrors").GetArrayLength() > 0)
                return BadRequest("The report contains formula errors.");
            var sheet = await report.Workbook.Sheets.AtAsync(0);
            var count = data.RootElement.GetProperty("items").GetArrayLength();
            await sheet.Print.ConfigureAsync(new { page = new { size = "A4", orientation = "portrait" }, margins = new { unit = "mm", left = 18, right = 18, top = 18, bottom = 18 }, area = $"A1:D{13 + count}", fitToPage = true, fitToWidth = 1, fitToHeight = 0, gridlines = false });
            var bytes = await report.Control.SaveAsync(StreamType.PDF, new SaveOptions { Pdf = new() { Sheet = sheet, Title = "Designed sales report", Locale = "en-US", TimeZone = "UTC" } });
            return File(bytes, "application/pdf", "designed-sales-report.pdf");
        }
        catch (Exception)
        {
            return BadRequest("The report preview could not be generated. Check the template and its merge definitions.");
        }
    }
}
