using System;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ConciliadorBancario;

// Herramienta independiente: no necesita Excel ni una conciliación abierta.
internal sealed class PdfFolioForm : Form
{
    private readonly TextBox _source = new() { ReadOnly = true, Dock = DockStyle.Fill };
    private readonly TextBox _destination = new() { ReadOnly = true, Dock = DockStyle.Fill };
    private readonly Button _selectPdf = new() { Text = "Elegir PDF", Dock = DockStyle.Fill };
    private readonly Button _selectFolder = new() { Text = "Elegir carpeta", Dock = DockStyle.Fill };
    private readonly Button _generate = new() { Text = "GENERAR PDF FOLIADO", AutoSize = true, Height = 36 };
    private readonly Button _close = new() { Text = "Cerrar", AutoSize = true, Height = 36 };
    private readonly ProgressBar _progress = new() { Dock = DockStyle.Fill, Minimum = 0, Maximum = 100 };
    private readonly Label _status = new() { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
    private CancellationTokenSource? _cts;

    internal PdfFolioForm()
    {
        Text = "Foliar PDF | Numeración correlativa";
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(760, 345);
        MinimumSize = new Size(580, 380);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9.3F);
        BackColor = Color.FromArgb(244, 247, 252);
        MinimizeBox = false;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 9,
            Padding = new Padding(16), Margin = Padding.Empty
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140));
        foreach (int height in new[] { 38, 24, 36, 24, 36, 56, 18, 25 })
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(layout);

        AddFull(new Label { Text = "FOLIAR DOCUMENTO PDF", Dock = DockStyle.Fill,
            Font = new Font("Segoe UI Semibold", 15F, FontStyle.Bold), ForeColor = Color.FromArgb(17, 32, 55),
            TextAlign = ContentAlignment.MiddleLeft }, 0);
        AddFull(MakeLabel("1. Seleccione el PDF original"), 1);
        layout.Controls.Add(_source, 0, 2);
        layout.Controls.Add(_selectPdf, 1, 2);
        AddFull(MakeLabel("2. Seleccione la carpeta de destino"), 3);
        layout.Controls.Add(_destination, 0, 4);
        layout.Controls.Add(_selectFolder, 1, 4);
        AddFull(new Label { Text = "Las páginas horizontales giran 90° a la izquierda antes de foliar. Numeración en la esquina superior derecha. " +
            "Use un PDF sin folios y con espacio libre en la esquina final. El original no se modifica.",
            Dock = DockStyle.Fill, ForeColor = Color.FromArgb(86, 103, 125), TextAlign = ContentAlignment.MiddleLeft }, 5);
        AddFull(_progress, 6);
        AddFull(_status, 7);
        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false, Padding = new Padding(0, 3, 0, 0), Margin = Padding.Empty };
        actions.Controls.Add(_generate);
        actions.Controls.Add(_close);
        AddFull(actions, 8);
        _generate.BackColor = Color.FromArgb(29, 89, 174);
        _generate.ForeColor = Color.White;
        _generate.FlatStyle = FlatStyle.Flat;
        _generate.FlatAppearance.BorderSize = 0;
        _generate.Padding = new Padding(12, 0, 12, 0);
        _generate.UseVisualStyleBackColor = false;
        _selectPdf.Click += (_, _) => SelectPdf();
        _selectFolder.Click += (_, _) => SelectFolder();
        _generate.Click += async (_, _) => await GenerateAsync();
        _close.Click += (_, _) => { if (_cts is not null) _cts.Cancel(); else Close(); };
        FormClosing += (_, e) => { if (_cts is not null) { e.Cancel = true; _cts.Cancel(); } };
        RefreshState();

        void AddFull(Control control, int row)
        {
            layout.Controls.Add(control, 0, row);
            layout.SetColumnSpan(control, 2);
        }
    }

    private static Label MakeLabel(string text) => new()
    {
        Text = text, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft,
        Font = new Font("Segoe UI Semibold", 9.3F, FontStyle.Bold)
    };

    private void SelectPdf()
    {
        using var dialog = new OpenFileDialog { Title = "Seleccione el PDF que desea foliar",
            Filter = "Archivos PDF (*.pdf)|*.pdf", CheckFileExists = true, Multiselect = false };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        _source.Text = dialog.FileName;
        _progress.Value = 0;
        _status.Text = "PDF seleccionado.";
        RefreshState();
    }

    private void SelectFolder()
    {
        using var dialog = new FolderBrowserDialog { Description = "Seleccione la carpeta de destino del PDF foliado",
            UseDescriptionForTitle = true, ShowNewFolderButton = true };
        if (Directory.Exists(_destination.Text)) dialog.SelectedPath = _destination.Text;
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        _destination.Text = dialog.SelectedPath;
        _progress.Value = 0;
        RefreshState();
    }

    private void RefreshState()
    {
        bool running = _cts is not null;
        _selectPdf.Enabled = _selectFolder.Enabled = !running;
        _generate.Enabled = !running && File.Exists(_source.Text) && Directory.Exists(_destination.Text);
        _close.Text = running ? "Cancelar" : "Cerrar";
    }

    private async Task GenerateAsync()
    {
        if (_cts is not null) return;
        string source = _source.Text, destination = _destination.Text;
        if (!File.Exists(source) || !Directory.Exists(destination)) { RefreshState(); return; }
        if (MessageBox.Show(this, "Las páginas horizontales se girarán 90° hacia la izquierda (sentido antihorario) antes de foliar. " +
            "Compruebe que el PDF no tenga folios previos y que la esquina superior derecha final esté libre. " +
            "Las firmas digitales del PDF no se conservarán como válidas en la copia modificada. ¿Continuar?",
            "Confirmar foliado", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        var cts = new CancellationTokenSource();
        _cts = cts;
        RefreshState();
        _progress.Value = 0;
        _status.Text = "Abriendo el PDF…";
        bool finished = false;
        var progress = new Progress<(int Done, int Total)>(p =>
        {
            if (finished || !ReferenceEquals(_cts, cts)) return;
            _progress.Value = Math.Min(99, (int)(100L * p.Done / Math.Max(1, p.Total)));
            _status.Text = $"Foliando página {p.Done} de {p.Total}…";
        });
        try
        {
            var result = await Task.Run(() => PdfFolioProcessor.Generate(source, destination, progress, cts.Token));
            finished = true;
            _progress.Value = 100;
            _status.Text = $"PDF foliado correctamente: {result.Pages} páginas.";
            MessageBox.Show(this, $"PDF foliado correctamente.\n\nPáginas: {result.Pages}\nNumeración: 1 a {result.Pages}\n\nArchivo generado:\n{result.Path}",
                "Foliado terminado", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (OperationCanceledException)
        {
            finished = true;
            _progress.Value = 0;
            _status.Text = "Foliado cancelado. No se publicó un archivo incompleto.";
        }
        catch (Exception ex)
        {
            finished = true;
            _progress.Value = 0;
            _status.Text = "No se pudo generar el PDF foliado.";
            MessageBox.Show(this, ex.Message, "Error al foliar PDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _cts = null;
            cts.Dispose();
            RefreshState();
        }
    }
}
