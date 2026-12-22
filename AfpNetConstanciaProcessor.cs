using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using SharpCompress.Archives;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

namespace ConciliadorBancario;

// Módulo 10: vincula constancias originales con las salidas completas del módulo 09.
// Nunca vuelve a resaltar una planilla ni modifica los originales de la constancia.
internal static class AfpNetConstanciaProcessor
{
    private const long PdfLimit = 200L * 1024 * 1024;
    private const long TotalLimit = 3L * 1024 * 1024 * 1024;
    private static readonly Regex PlanillaLabel = new(@"\b(?:NUMERO|NRO\.?|N[°ºO]\.?)[\s]*DE[\s]*PLANILLA\b", RegexOptions.Compiled);
    private static readonly Regex NumberAfter = new(@"^\s*[:.\-]?\s*([0-9]{6,20})(?![0-9A-Z])", RegexOptions.Compiled);
    private static readonly Regex NumberOnly = new(@"^\s*([0-9]{6,20})\s*$", RegexOptions.Compiled);
    internal sealed record Issue(string File, string Message);
    internal sealed record Outcome(IReadOnlyList<string> ConsolidationFiles, int CreatedPdfCount, IReadOnlyList<Issue> Issues);
    private sealed record Document(string Path, string Number, string Problem);
    private sealed record Detail(string Number, string Receipt, string Plan, string Status, string Pair, string Note);
    private sealed record WordBox(string Text, double Left, double Right, double Mid);
    private sealed record Line(double Mid, List<WordBox> Words);

    internal static Outcome Generate(string archivePath, IReadOnlyList<string> paidFiles, string root,
        IProgress<PreparationProgress> progress, CancellationToken ct, bool receiptFirst = true)
    {
        if (paidFiles.Count == 0) throw new InvalidDataException("AFP NET CONSTANCIA DE PAGO requiere resultados del módulo 09.");
        if (!new[] { ".zip", ".rar" }.Contains(Path.GetExtension(archivePath), StringComparer.OrdinalIgnoreCase))
            throw new InvalidDataException("AFP NET CONSTANCIA DE PAGO requiere ZIP o RAR.");
        string folder = Path.Combine(root, "08_AFP_NET_CONSTANCIA_DE_PAGO");
        string originals = Path.Combine(folder, "CONSTANCIAS_ORIGINALES");
        string pairs = Path.Combine(folder, "PARES_CONSTANCIA_PLANILLA");
        Directory.CreateDirectory(originals);
        Directory.CreateDirectory(pairs);
        var receiptPaths = Extract(archivePath, originals, ct);
        var receipts = receiptPaths.Select(p => ReadNumber(p, ct)).ToList();
        var plans = paidFiles.Select(p => ReadNumber(p, ct)).ToList();
        var receiptGroups = receipts.Where(d => d.Number.Length > 0).ToLookup(d => d.Number, StringComparer.Ordinal);
        var planGroups = plans.Where(d => d.Number.Length > 0).ToLookup(d => d.Number, StringComparer.Ordinal);
        var consumedReceipts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var consolidation = new List<string>();
        var details = new List<Detail>();
        var issues = new List<Issue>();
        int paired = 0;
        int pairIndex = 0;
        foreach (var plan in plans)
        {
            ct.ThrowIfCancellationRequested();
            string note;
            var matches = receiptGroups[plan.Number].ToList();
            if (plan.Number.Length == 0) note = plan.Problem;
            else if (planGroups[plan.Number].Count() != 1) note = "Número duplicado en planillas pagadas; no se vincula automáticamente.";
            else if (matches.Count == 0) note = "No se encontró constancia para este número de planilla.";
            else if (matches.Count != 1) note = "Número duplicado en constancias; no se vincula automáticamente.";
            else
            {
                var receipt = matches[0];
                string pair = Path.Combine(pairs, $"{++pairIndex:00000}_{plan.Number}_CONSTANCIA_PLANILLA.pdf");
                try
                {
                    MergePair(receiptFirst ? receipt.Path : plan.Path, receiptFirst ? plan.Path : receipt.Path, pair, ct);
                    consolidation.Add(pair); // no añadir la planilla una segunda vez
                    consumedReceipts.Add(receipt.Path);
                    paired++;
                    details.Add(new Detail(plan.Number, Rel(receipt.Path), Rel(plan.Path), "VINCULADO", Rel(pair),
                        (receiptFirst ? "Constancia completa seguida de planilla pagada completa" : "Planilla pagada completa seguida de constancia completa") + "; coincidencia por número, no certifica pago."));
                    progress.Report(new(98, $"AFP NET CONSTANCIA: planilla {plan.Number} vinculada."));
                    continue;
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    note = "No se pudo unir el par: " + ex.Message;
                }
            }
            // Conservar siempre la planilla pagada en el consolidado, aun sin pareja.
            consolidation.Add(plan.Path);
            details.Add(new Detail(plan.Number, "", Rel(plan.Path), "PLANILLA SIN VINCULAR", "", note));
            issues.Add(new Issue(Rel(plan.Path), note));
        }
        foreach (var receipt in receipts)
        {
            ct.ThrowIfCancellationRequested();
            if (consumedReceipts.Contains(receipt.Path)) continue;
            string note = receipt.Number.Length == 0 ? receipt.Problem :
                receiptGroups[receipt.Number].Count() > 1 ? "Número duplicado en constancias." :
                planGroups[receipt.Number].Count() == 0 ? "No existe planilla pagada con este número." :
                planGroups[receipt.Number].Count() > 1 ? "Número duplicado en planillas pagadas." :
                "No se pudo generar el par; revisar el detalle de la planilla.";
            details.Add(new Detail(receipt.Number, Rel(receipt.Path), "", "CONSTANCIA SIN VINCULAR", "", note));
            issues.Add(new Issue(Rel(receipt.Path), note));
        }
        WriteReport(root, plans.Count, receipts.Count, paired, details, ct);
        progress.Report(new(98, $"AFP NET CONSTANCIA: {paired} pares; {issues.Count} documentos para revisión."));
        return new Outcome(consolidation, receiptPaths.Count + paired, issues);
        string Rel(string path) => Path.GetRelativePath(root, path);
    }

    private static List<string> Extract(string archivePath, string folder, CancellationToken ct)
    {
        using var archive = ArchiveFactory.Open(archivePath);
        var entries = archive.Entries.Where(e => !e.IsDirectory && !string.IsNullOrEmpty(e.Key) && e.Key.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
            .OrderBy(e => e.Key, StringComparer.OrdinalIgnoreCase).ToList();
        if (entries.Count == 0) throw new InvalidDataException("El ZIP/RAR de constancias no contiene PDF.");
        if (entries.Count > 20000) throw new InvalidDataException("Demasiados PDF en el ZIP/RAR de constancias.");
        var output = new List<string>();
        long total = 0;
        foreach (var entry in entries)
        {
            ct.ThrowIfCancellationRequested();
            if (entry.Size > PdfLimit || entry.Size > TotalLimit - total)
                throw new InvalidDataException("El ZIP/RAR de constancias excede los límites de tamaño.");
            string name = Path.GetFileNameWithoutExtension(Path.GetFileName(entry.Key.Replace('\\', '/')));
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            if (name.Length > 100) name = name.Substring(0, 100);
            string path = Path.Combine(folder, $"{output.Count + 1:00000}_{name}.pdf");
            using (var source = entry.OpenEntryStream())
            using (var target = new FileStream(path, FileMode.CreateNew))
            {
                var buffer = new byte[81920];
                long written = 0;
                int read;
                while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
                {
                    ct.ThrowIfCancellationRequested();
                    written += read;
                    total += read;
                    if (written > PdfLimit || total > TotalLimit) throw new InvalidDataException("ZIP/RAR de constancias demasiado grande.");
                    target.Write(buffer, 0, read);
                }
            }
            output.Add(path);
        }
        return output;
    }

    private static string Normalize(string text) => new string(text.ToUpperInvariant().Normalize(NormalizationForm.FormD)
        .Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray());

    // Busca únicamente la etiqueta explícita Número de Planilla (no el nombre del archivo,
    // Número de Operación, RUC o período). Los números contradictorios quedan para revisión.
    private static Document ReadNumber(string path, CancellationToken ct)
    {
        var numbers = new HashSet<string>(StringComparer.Ordinal);
        try
        {
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(path);
            for (int n = 1; n <= pdf.NumberOfPages; n++)
            {
                ct.ThrowIfCancellationRequested();
                var page = pdf.GetPage(n);
                var words = NearestNeighbourWordExtractor.Instance.GetWords(page.Letters)
                    .Select(w => new WordBox(Normalize(w.Text), w.BoundingBox.Left, w.BoundingBox.Right,
                        (w.BoundingBox.Top + w.BoundingBox.Bottom) / 2)).OrderByDescending(w => w.Mid).ToList();
                var lines = new List<Line>();
                foreach (var word in words)
                {
                    if (lines.Count == 0 || Math.Abs(lines[lines.Count - 1].Mid - word.Mid) > 3.0)
                        lines.Add(new Line(word.Mid, new List<WordBox>()));
                    lines[lines.Count - 1].Words.Add(word);
                }
                for (int i = 0; i < lines.Count; i++)
                {
                    var line = lines[i].Words.OrderBy(w => w.Left).ToList();
                    string text = string.Join(" ", line.Select(w => w.Text));
                    foreach (System.Text.RegularExpressions.Match label in PlanillaLabel.Matches(text))
                    {
                        string suffix = text.Substring(label.Index + label.Length);
                        var sameLine = NumberAfter.Match(suffix);
                        if (sameLine.Success) { numbers.Add(sameLine.Groups[1].Value); continue; }
                        // Si la etiqueta está sola al final de la línea, aceptar únicamente
                        // una línea inferior cercana que contenga solo el número, alineada.
                        if (suffix.Trim().Trim(':', '-', '.').Trim().Length != 0 || i + 1 >= lines.Count) continue;
                        var next = lines[i + 1];
                        if (lines[i].Mid - next.Mid > 22) continue;
                        var nextWords = next.Words.OrderBy(w => w.Left).ToList();
                        var number = NumberOnly.Match(string.Join(" ", nextWords.Select(w => w.Text)));
                        if (!number.Success) continue;
                        int offset = 0;
                        WordBox labelWord = line[0];
                        foreach (var w in line)
                        {
                            if (label.Index < offset + w.Text.Length) { labelWord = w; break; }
                            offset += w.Text.Length + 1;
                        }
                        if (Math.Abs(nextWords[0].Left - labelWord.Left) <= 25) numbers.Add(number.Groups[1].Value);
                    }
                }
            }
            return numbers.Count == 1 ? new Document(path, numbers.Single(), "") :
                new Document(path, "", numbers.Count == 0 ? "Número de Planilla no legible o no identificado en el contenido (sin OCR)." :
                    "Se identificaron varios números de planilla diferentes; revisión manual.");
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            return new Document(path, "", "No se pudo leer el PDF: " + ex.Message);
        }
    }

    private static void MergePair(string first, string second, string output, CancellationToken ct)
    {
        string temp = output + ".tmp";
        try
        {
            using (var merged = new PdfDocument())
            using (var a = PdfReader.Open(first, PdfDocumentOpenMode.Import))
            using (var b = PdfReader.Open(second, PdfDocumentOpenMode.Import))
            {
                if (a.PageCount == 0 || b.PageCount == 0) throw new InvalidDataException("Uno de los PDF no tiene páginas.");
                foreach (var source in new[] { a, b })
                    for (int i = 0; i < source.PageCount; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        merged.AddPage(source.Pages[i]);
                    }
                merged.Save(temp);
            }
            ct.ThrowIfCancellationRequested();
            File.Move(temp, output);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }

    private static void WriteReport(string root, int plans, int receipts, int paired, List<Detail> details, CancellationToken ct)
    {
        using var book = new XLWorkbook();
        var summary = book.AddWorksheet("RESUMEN");
        var linked = book.AddWorksheet("VINCULADOS");
        var review = book.AddWorksheet("POR REVISAR");
        summary.Cell(1, 1).Value = "RESULTADO AFP NET CONSTANCIA DE PAGO";
        summary.Cell(1, 2).Value = "CANTIDAD";
        var metrics = new (string Label, int Value)[] { ("Planillas pagadas recibidas del módulo 09", plans),
            ("Constancias extraídas", receipts), ("Pares vinculados", paired), ("Planillas sin vincular", plans - paired),
            ("Constancias sin vincular", receipts - paired), ("Documentos para revisión", plans + receipts - 2 * paired) };
        for (int i = 0; i < metrics.Length; i++)
        {
            summary.Cell(i + 2, 1).Value = metrics[i].Label;
            summary.Cell(i + 2, 2).Value = metrics[i].Value;
        }
        summary.Cell(9, 1).Value = "Coincidencia por número de planilla; no certifica pago ni autenticidad.";
        summary.Cell(10, 1).Value = "Constancias sin vínculo: conservadas en originales, fuera del consolidado.";
        summary.Cell(11, 1).Value = "Planillas sin vínculo: conservadas dentro del consolidado.";
        summary.Column(1).Width = 88;
        summary.Column(2).Width = 18;
        Header(summary, 2);
        string[] headers = { "NÚMERO DE PLANILLA", "CONSTANCIA", "PLANILLA PAGADA", "ESTADO", "PDF DEL PAR", "OBSERVACIÓN" };
        foreach (var ws in new[] { linked, review })
        {
            for (int i = 0; i < headers.Length; i++) ws.Cell(1, i + 1).Value = headers[i];
            Header(ws, headers.Length);
            ws.Column(1).Style.NumberFormat.Format = "@";
            double[] widths = { 25, 65, 65, 30, 65, 75 };
            for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
            int row = 1;
            foreach (var d in details.Where(d => (d.Status == "VINCULADO") == (ws == linked)))
            {
                ct.ThrowIfCancellationRequested();
                row++;
                string[] values = { d.Number, d.Receipt, d.Plan, d.Status, d.Pair, d.Note };
                for (int i = 0; i < values.Length; i++) ws.Cell(row, i + 1).Value = values[i].Length > 32000 ? values[i].Substring(0, 32000) : values[i];
                ws.Cell(row, 4).Style.Fill.BackgroundColor = XLColor.FromHtml(ws == linked ? "#DCFCE7" : "#FEE2E2");
            }
            ws.Range(1, 1, row, headers.Length).SetAutoFilter();
            ws.SheetView.FreezeRows(1);
        }
        ct.ThrowIfCancellationRequested();
        book.SaveAs(Path.Combine(root, "RESUMEN_AFP_NET_CONSTANCIA_DE_PAGO.xlsx"));
    }

    private static void Header(IXLWorksheet ws, int columns)
    {
        var range = ws.Range(1, 1, 1, columns);
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#14243D");
        range.Style.Font.FontColor = XLColor.White;
        range.Style.Font.Bold = true;
        ws.Row(1).Height = 25;
    }
}
