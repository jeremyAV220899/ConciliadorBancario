using System.Globalization;
using SharpCompress.Archives;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

namespace ConciliadorBancario;

// AFP NET: conserva las planillas completas; resalta la fila completa para impresión en color o gris.
internal static class AfpNetProcessor
{
    private const long PdfLimit = 200L * 1024 * 1024;
    private const long TotalLimit = 3L * 1024 * 1024 * 1024;
    private sealed record WordBox(string Text, double Left, double Top, double Right, double Bottom)
    {
        public double Mid => (Top + Bottom) / 2;
    }
    private sealed record Mark(double Left, double Top, double Right, double Bottom);
    private static string Key(string value) => new string(value.ToUpperInvariant().Normalize(NormalizationForm.FormD)
        .Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark && char.IsLetterOrDigit(c)).ToArray());

    private static string Code(string value) => new string(value.Where(c => !char.IsWhiteSpace(c)).ToArray()).ToUpperInvariant();
    private static bool IsCuspp(string value) => Regex.IsMatch(value, @"^\d{6}[\p{L}0-9]{6}$");

    // Leer AFP directamente, sin exigir DNI ni nombre en la misma fila.
    private static HashSet<string> ReadCodes(string excelPath, IProgress<PreparationProgress> progress)
    {
        var wanted = new HashSet<string>(StringComparer.Ordinal);
        bool found = false;
        int invalid = 0;
        using var wb = new XLWorkbook(excelPath);
        foreach (var sheet in wb.Worksheets)
        {
            var rows = sheet.RowsUsed().Take(200000).ToList();
            var header = rows.Take(25).SelectMany(r => r.CellsUsed())
                .FirstOrDefault(c => string.Equals(c.GetFormattedString().Trim(), "AFP", StringComparison.OrdinalIgnoreCase));
            if (header is null) continue;
            found = true;
            foreach (var row in rows.Where(r => r.RowNumber() > header.Address.RowNumber))
            {
                string code = Code(row.Cell(header.Address.ColumnNumber).GetFormattedString());
                if (code.Length == 0) continue;
                if (IsCuspp(code)) wanted.Add(code); else invalid++;
            }
        }
        if (!found) throw new InvalidDataException("AFP NET: falta la columna AFP en el Excel inicial.");
        progress.Report(new(96, $"AFP NET: {wanted.Count} CUSPP únicos en Excel; {invalid} códigos inválidos omitidos."));
        if (wanted.Count == 0) progress.Report(new(96, "AFP NET: no hay CUSPP válidos; los PDF se conservarán sin resaltado."));
        return wanted;
    }

    internal static List<string> Generate(string archivePath, string excelPath, string root,
        IProgress<PreparationProgress> progress, CancellationToken ct)
    {
        if (!new[] { ".zip", ".rar" }.Contains(Path.GetExtension(archivePath), StringComparer.OrdinalIgnoreCase))
            throw new InvalidDataException("AFP NET requiere un archivo ZIP o RAR.");
        var wanted = ReadCodes(excelPath, progress);
        var folder = Path.Combine(root, "06_AFP_NET_PDF_COMPLETO_SUBRAYADO");
        Directory.CreateDirectory(folder);
        var temp = Path.Combine(Path.GetTempPath(), "AFP_NET_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        var outputs = new List<string>();
        long cumulative = 0;
        try
        {
            using var archive = ArchiveFactory.Open(archivePath);
            var entries = archive.Entries.Where(e => !e.IsDirectory && !string.IsNullOrEmpty(e.Key) && e.Key.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                .OrderBy(e => e.Key, StringComparer.OrdinalIgnoreCase).ToList();
            if (entries.Count == 0) throw new InvalidDataException("El ZIP/RAR de AFP NET no contiene PDF.");
            if (entries.Count > 20000) throw new InvalidDataException("Demasiados PDF en el ZIP/RAR AFP NET.");
            for (int i = 0; i < entries.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                var entry = entries[i];
                if (entry.Size > PdfLimit || entry.Size > TotalLimit - cumulative)
                    throw new InvalidDataException("El ZIP/RAR AFP NET excede los límites de tamaño.");
                var input = Path.Combine(temp, $"{i + 1:00000}.pdf");
                using (var source = entry.OpenEntryStream())
                using (var target = File.Create(input))
                {
                    var buffer = new byte[81920];
                    long written = 0;
                    int read;
                    while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        ct.ThrowIfCancellationRequested();
                        written += read;
                        cumulative += read;
                        if (written > PdfLimit || cumulative > TotalLimit) throw new InvalidDataException("ZIP/RAR AFP NET demasiado grande.");
                        target.Write(buffer, 0, read);
                    }
                }
                string name = Path.GetFileNameWithoutExtension(Path.GetFileName(entry.Key.Replace('\\', '/')));
                foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
                if (name.Length > 110) name = name.Substring(0, 110);
                string output = Path.Combine(folder, name + "_SUBRAYADO.pdf");
                if (File.Exists(output)) output = Path.Combine(folder, $"{i + 1:00000}_{Guid.NewGuid():N}_{name}_SUBRAYADO.pdf");
                int marked = Highlight(input, output, wanted, ct, out int pages, out int rows);
                outputs.Add(output);
                progress.Report(new(98, $"AFP NET: {Path.GetFileName(entry.Key.Replace('\\', '/'))} | {pages} páginas | {rows} afiliados leídos | {marked} filas resaltadas."));
            }
            return outputs;
        }
        finally { try { Directory.Delete(temp, true); } catch { } }
    }

    private static int Highlight(string input, string output, HashSet<string> wanted, CancellationToken ct,
        out int pages, out int rows)
    {
        var marks = new Dictionary<int, List<Mark>>();
        rows = 0;
        int marked = 0;
        using (var source = UglyToad.PdfPig.PdfDocument.Open(input))
        {
            pages = source.NumberOfPages;
            if (pages == 0) throw new InvalidDataException("Planilla AFP NET vacía.");
            var first = Key(source.GetPage(1).Text);
            if (!first.Contains("CUSPP") || !first.Contains("PLANILLA") || !first.Contains("PREVISIONALES"))
                throw new InvalidDataException("PDF no reconocido como planilla AFP NET: " + Path.GetFileName(output));
            for (int n = 1; n <= pages; n++)
            {
                ct.ThrowIfCancellationRequested();
                var page = source.GetPage(n);
                // Plantillas suministradas: A4 horizontal (842 x 595 pt).
                // Se escalan las coordenadas para pequeñas diferencias de tamaño.
                if (Math.Abs(page.Width / page.Height - 842.0 / 595.0) > .035)
                    throw new InvalidDataException("Formato de página AFP NET no reconocido: " + Path.GetFileName(output));
                double sx = page.Width / 842.0, sy = page.Height / 595.0;
                var words = NearestNeighbourWordExtractor.Instance.GetWords(page.Letters).Select(w => new WordBox(w.Text,
                    w.BoundingBox.Left, page.Height - w.BoundingBox.Top, w.BoundingBox.Right, page.Height - w.BoundingBox.Bottom))
                    .Where(w => w.Bottom - w.Top <= 11 * sy && w.Bottom > w.Top).ToList();
                // Nro en la primera columna; CUSPP y Nombre en las dos siguientes.
                var anchors = words.Where(w => w.Left >= 12*sx && w.Right <= 31*sx && Regex.IsMatch(w.Text.Trim(), @"^\d{1,5}$")
                    && w.Mid >= (n == 1 ? 305 : 35)*sy && w.Mid < 560*sy).OrderBy(w => w.Mid).ToList();
                foreach (var anchor in anchors)
                {
                    var line = words.Where(w => Math.Abs(w.Mid - anchor.Mid) <= 3.0*sy).OrderBy(w => w.Left).ToList();
                    var codes = line.Where(w => w.Left >= 30*sx && w.Right <= 90*sx).ToList();
                    string cuspp = Code(string.Concat(codes.Select(w => w.Text)));
                    if (!IsCuspp(cuspp)) continue;
                    rows++;
                    if (!wanted.Contains(cuspp)) continue;
                    // Franja de toda la tabla, sin invadir registros vecinos.
                    double left = 15*sx;
                    double right = 827*sx;
                    double top = anchor.Mid - 4.6*sy;
                    double bottom = anchor.Mid + 4.6*sy;
                    if (!marks.TryGetValue(n, out var list)) marks[n] = list = new();
                    if (list.Any(m => Math.Abs(m.Top-top) < 2*sy)) continue;
                    list.Add(new Mark(left, top, right, bottom));
                    marked++;
                }
            }
        }
        if (rows == 0) throw new InvalidDataException("No se pudieron leer filas AFP NET: " + Path.GetFileName(output));
        if (marked == 0) { File.Copy(input, output); return 0; }
        using (var doc = PdfReader.Open(input, PdfDocumentOpenMode.Modify))
        {
            foreach (var group in marks)
            {
                ct.ThrowIfCancellationRequested();
                var page = doc.Pages[group.Key - 1];
                using var gfx = XGraphics.FromPdfPage(page, XGraphicsPdfPageOptions.Append);
                // Gris translúcido: conserva las letras y líneas originales.
                var gray = new XSolidBrush(XColor.FromArgb(45, 0, 0, 0));
                var border = new XPen(XColors.Black, 0.65);
                foreach (var m in group.Value)
                    gfx.DrawRectangle(border, gray, m.Left, m.Top, m.Right-m.Left, m.Bottom-m.Top);
            }
            doc.Save(output);
        }
        return marked;
    }

    // Mantiene el generador V35 intacto. AFP se agrega al final de su salida,
    // antes de comprimir la carpeta. Solo se modifica una salida inequívoca.
    internal static int AppendToConsolidated(string root, IReadOnlyList<string> afpFiles,
        HashSet<string> previous, int existingPages, CancellationToken ct)
    {
        string? existing = null;
        if (existingPages > 0)
        {
            var candidates = new List<string>();
            foreach (var path in Directory.GetFiles(root, "*.pdf", SearchOption.AllDirectories).Where(p => !previous.Contains(p)))
            {
                ct.ThrowIfCancellationRequested();
                using var candidate = PdfReader.Open(path, PdfDocumentOpenMode.Import);
                if (candidate.PageCount == existingPages) candidates.Add(path);
            }
            if (candidates.Count != 1) throw new InvalidDataException("AFP NET: no se pudo identificar un único PDF consolidado. Los PDF AFP resaltados se conservan en la carpeta de resultados.");
            existing = candidates[0];
        }
        string output = existing ?? Path.Combine(root, "PDF_CONSOLIDADO.pdf");
        if (existing is null && File.Exists(output)) throw new IOException("Ya existe un PDF consolidado inesperado.");
        string temp = output + "." + Guid.NewGuid().ToString("N") + ".tmp";
        var sources = new List<PdfDocument>();
        int count;
        try
        {
            using (var merged = new PdfDocument())
            {
                IEnumerable<string> paths = existing is null ? afpFiles : new[] { existing }.Concat(afpFiles);
                foreach (var path in paths)
                {
                    ct.ThrowIfCancellationRequested();
                    var doc = PdfReader.Open(path, PdfDocumentOpenMode.Import);
                    sources.Add(doc);
                    for (int i = 0; i < doc.PageCount; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        merged.AddPage(doc.Pages[i]);
                    }
                }
                count = merged.PageCount;
                merged.Save(temp);
            }
            foreach (var source in sources) source.Dispose();
            sources.Clear();
            ct.ThrowIfCancellationRequested();
            File.Move(temp, output, existing is not null);
            return count;
        }
        finally
        {
            foreach (var source in sources) source.Dispose();
            if (File.Exists(temp)) File.Delete(temp);
        }
    }
}
