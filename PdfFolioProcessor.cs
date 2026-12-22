using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace ConciliadorBancario;

internal static class PdfFolioProcessor
{
    internal sealed record Result(string Path, int Pages);

    // Referencia: Arial Bold 14 pt, esquina superior derecha, margen de 15 pt.
    private const double FontSize = 14;
    private const double RightMargin = 15;
    private const double TopMargin = 17.5; // borde visible del glifo, no línea base

    internal static Result Generate(string source, string destination,
        IProgress<(int Done, int Total)> progress, CancellationToken ct)
    {
        if (!File.Exists(source)) throw new FileNotFoundException("No se encontró el PDF original.", source);
        if (!Directory.Exists(destination)) throw new DirectoryNotFoundException("No se encontró la carpeta de destino.");
        if (!Path.GetExtension(source).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Seleccione un archivo PDF.");

        // El temporal queda en el destino: sólo se publica al finalizar con éxito.
        string temporary = Path.Combine(destination, ".foliado_" + Guid.NewGuid().ToString("N") + ".tmp");
        int pages;
        try
        {
            ct.ThrowIfCancellationRequested();
            using (var doc = PdfReader.Open(source, PdfDocumentOpenMode.Modify))
            using (var font = new FontFamily("Arial"))
            {
                pages = doc.PageCount;
                if (pages == 0) throw new InvalidDataException("El PDF no contiene páginas.");
                for (int i = 0; i < pages; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    AppendFolio(doc.Pages[i], i + 1, font);
                    progress.Report((i + 1, pages));
                }
                ct.ThrowIfCancellationRequested();
                doc.Save(temporary);
            }
            ct.ThrowIfCancellationRequested();
            // Reabrir la copia antes de publicarla: verificar que se conservaron todas las páginas.
            using (var check = PdfReader.Open(temporary, PdfDocumentOpenMode.Import))
                if (check.PageCount != pages) throw new InvalidDataException("No coincide el número de páginas de la copia.");
            ct.ThrowIfCancellationRequested();
            string stem = Path.GetFileNameWithoutExtension(source) + "_FOLIADO";
            for (int suffix = 1; ; suffix++)
            {
                ct.ThrowIfCancellationRequested();
                string name = stem + (suffix == 1 ? "" : "_" + suffix.ToString(CultureInfo.InvariantCulture)) + ".pdf";
                string target = Path.Combine(destination, name);
                try
                {
                    // No sobrescribir el original ni un foliado existente, incluso si aparece durante el proceso.
                    File.Move(temporary, target);
                    return new Result(target, pages);
                }
                catch (IOException) when (File.Exists(target)) { }
            }
        }
        finally
        {
            try { if (File.Exists(temporary)) File.Delete(temporary); }
            catch { /* No ocultar el error original por un fallo de limpieza. */ }
        }
    }

    private static void AppendFolio(PdfPage page, int number, FontFamily font)
    {
        // Se usa el contorno vectorial de Arial instalado en Windows para no depender
        // de la variante GDI/Core de PDFsharp ni cambiar su configuración de fuentes.
        // No se rasteriza la página y no se cubre el contenido con un rectángulo blanco.
        using var glyph = new GraphicsPath(FillMode.Alternate);
        using var format = (StringFormat)StringFormat.GenericTypographic.Clone();
        glyph.AddString(number.ToString(CultureInfo.InvariantCulture), font, (int)FontStyle.Bold,
            (float)FontSize, new PointF(0, 0), format);
        glyph.Flatten(null, 0.035F);
        RectangleF bounds = glyph.GetBounds();

        var media = page.MediaBox;
        var crop = page.CropBox;
        double ml = Math.Min(media.X1, media.X2), mr = Math.Max(media.X1, media.X2);
        double mb = Math.Min(media.Y1, media.Y2), mt = Math.Max(media.Y1, media.Y2);
        double left = ml, right = mr, bottom = mb, top = mt;
        if (crop.X1 != crop.X2 && crop.Y1 != crop.Y2)
        {
            left = Math.Max(ml, Math.Min(crop.X1, crop.X2));
            right = Math.Min(mr, Math.Max(crop.X1, crop.X2));
            bottom = Math.Max(mb, Math.Min(crop.Y1, crop.Y2));
            top = Math.Min(mt, Math.Max(crop.Y1, crop.Y2));
        }
        double width = right - left, height = top - bottom;
        int rotation = ((page.Rotate % 360) + 360) % 360;
        if (rotation != 0 && rotation != 90 && rotation != 180 && rotation != 270)
            throw new InvalidDataException($"Rotación PDF no admitida en página {number}.");
        double visualWidth = rotation == 90 || rotation == 270 ? height : width;
        double visualHeight = rotation == 90 || rotation == 270 ? width : height;

        // Normalizar la orientación VISIBLE antes de calcular el folio.
        // No basta con comparar MediaBox: algunos PDF tienen /Rotate o CropBox.
        // El giro antihorario (90° a la izquierda) conserva las cajas y el contenido original de la página.
        // Las páginas verticales y cuadradas conservan su orientación.
        if (visualWidth > visualHeight)
        {
            rotation = (rotation + 270) % 360;
            page.Rotate = rotation;
            (visualWidth, visualHeight) = (visualHeight, visualWidth);
        }

        // /UserUnit (PDF 1.6+) define el tamaño físico de las unidades de usuario.
        double unit = page.Elements.GetReal("/UserUnit");
        if (unit <= 0 || double.IsNaN(unit) || double.IsInfinity(unit)) unit = 1;
        if (visualWidth < (RightMargin + bounds.Width + 2) / unit ||
            visualHeight < (TopMargin + bounds.Height + 2) / unit)
            throw new InvalidDataException($"La página {number} es demasiado pequeña para el folio.");

        // Coordenadas visibles (origen arriba-izquierda) -> coordenadas PDF reales.
        (double X, double Y) Map(PointF point)
        {
            double u = visualWidth - RightMargin / unit + (point.X - bounds.Right) / unit;
            double v = TopMargin / unit + (point.Y - bounds.Top) / unit;
            return rotation switch
            {
                90 => (left + v, bottom + u),
                180 => (right - u, bottom + v),
                270 => (right - v, top - u),
                _ => (left + u, top - v)
            };
        }

        // El folio tiene su propio estado gráfico q/Q y relleno negro.
        // Se conservan las instrucciones originales y se aíslan antes de dibujar.
        var commands = new StringBuilder("q\n0 g\n");
        PointF[] points = glyph.PathPoints;
        byte[] types = glyph.PathTypes;
        for (int i = 0; i < points.Length; i++)
        {
            var p = Map(points[i]);
            int kind = types[i] & 7;
            if (kind != 0 && kind != 1) throw new InvalidDataException("No se pudo convertir el contorno del número.");
            commands.Append(p.X.ToString("0.#####", CultureInfo.InvariantCulture)).Append(' ')
                .Append(p.Y.ToString("0.#####", CultureInfo.InvariantCulture)).Append(kind == 0 ? " m\n" : " l\n");
            if ((types[i] & 128) != 0) commands.Append("h\n");
        }
        commands.Append("f*\nQ\n");
        // Unir los streams decodificados evita modificar streams compartidos y
        // evita insertar q/Q directamente dentro de streams comprimidos.
        // No se modifican las imágenes, recursos ni cajas de la página.
        var contents = page.Contents;
        byte[] original = contents.Elements.Count == 0 ? Array.Empty<byte>()
            : contents.CreateSingleContent().Stream.UnfilteredValue;
        using var combined = new MemoryStream();
        combined.Write(Encoding.ASCII.GetBytes("q\n"));
        combined.Write(original);
        combined.Write(Encoding.ASCII.GetBytes("\nQ\n"));
        combined.Write(Encoding.ASCII.GetBytes(commands.ToString()));
        contents.Elements.Clear();
        contents.AppendContent().CreateStream(combined.ToArray());
    }
}
