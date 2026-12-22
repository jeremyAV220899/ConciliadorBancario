using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ConciliadorBancario;

// Conserva las clases originales de configuración. Migra sus preferencias al primer uso.
internal static class ThreeBlockOrderSettings
{
    internal const string Presented = "AFP NET PRESENTADA";
    internal const string Paid = "AFP NET PAGADA";
    internal const string Receipt = "AFP NET CONSTANCIA DE PAGO";
    internal static readonly string[] PaymentOrder = DocumentOrderSettings.DefaultOrder
        .Where(s => DocumentOrderSettings.PaymentOrder.Contains(s)).ToArray();
    internal static readonly string[] AdditionalOrder = { "CTR", "VIDA LEY", Presented };
    internal static readonly string[] PaidOrder = { Receipt, Paid };
    internal const string PaymentsBlock = "1. PAGOS";
    internal const string AdditionalBlock = "2. DOCUMENTOS ADICIONALES";
    internal const string PaidBlock = "3. AFP PAGADA";
    internal static readonly string[] DefaultBlockOrder = { PaymentsBlock, AdditionalBlock, PaidBlock };

    internal static string[] SectionsForBlock(string block) => block switch
    {
        PaymentsBlock => PaymentOrder,
        AdditionalBlock => AdditionalOrder,
        PaidBlock => PaidOrder,
        _ => Array.Empty<string>()
    };

    private static string NormalizeSection(string section) =>
        string.Equals(section.Trim(), "AFP NET", StringComparison.OrdinalIgnoreCase) ? Presented : section.Trim();

    internal static string[] GetBlockOrder(IEnumerable<string> order) => order.Select(NormalizeSection)
        .Select(section => DefaultBlockOrder.FirstOrDefault(block => SectionsForBlock(block).Contains(section, StringComparer.OrdinalIgnoreCase)))
        .OfType<string>().Concat(DefaultBlockOrder).Distinct(StringComparer.Ordinal).ToArray();

    // Se conserva el formato anterior: una sección por línea. El orden de los grupos
    // contiguos representa el orden general; los documentos dentro de cada grupo conservan su orden.
    internal static string[] Compose(IEnumerable<string> blockOrder, IEnumerable<string> sectionOrder)
    {
        var sections = sectionOrder.Select(NormalizeSection).ToArray();
        return blockOrder.Where(block => DefaultBlockOrder.Contains(block)).Concat(DefaultBlockOrder)
            .Distinct(StringComparer.Ordinal).SelectMany(block =>
            {
                var defaults = SectionsForBlock(block);
                return sections.Select(s => defaults.FirstOrDefault(d => string.Equals(d, s, StringComparison.OrdinalIgnoreCase)))
                    .OfType<string>().Concat(defaults).Distinct(StringComparer.OrdinalIgnoreCase);
            }).ToArray();
    }

    private static string SettingsPath => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "ConciliadorBancario", "orden_pdf_tres_bloques.txt");

    internal static string[] Normalize(IEnumerable<string> order)
    {
        var input = order.ToArray();
        return Compose(GetBlockOrder(input), input);
    }
    internal static string[] Load()
    {
        if (File.Exists(SettingsPath))
        {
            try { return Normalize(File.ReadAllLines(SettingsPath)); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        return Compose(DefaultBlockOrder, DocumentOrderSettings.Load());
    }
    internal static void Save(IEnumerable<string> order)
    {
        string path = SettingsPath;
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try { File.WriteAllLines(temp, Normalize(order), new UTF8Encoding(true)); File.Move(temp, path, true); }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
    internal static bool ReceiptFirst(IEnumerable<string> order) => Normalize(order).First(s => PaidOrder.Contains(s)) == Receipt;
}

internal sealed class ThreeBlockOrderForm : Form
{
    private readonly ListBox _general = new();
    private readonly ListBox _payments = new();
    private readonly ListBox _additional = new();
    private readonly ListBox _paid = new();
    internal IReadOnlyList<string> SelectedOrder { get; private set; }

    internal ThreeBlockOrderForm(IEnumerable<string> current)
    {
        SelectedOrder = ThreeBlockOrderSettings.Normalize(current);
        Text = "Configurar orden del PDF final | Orden general y por bloque";
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9F);
        var work = Screen.FromPoint(Cursor.Position).WorkingArea;
        ClientSize = new Size(Math.Min(1120, Math.Max(720, work.Width - 50)), Math.Min(680, Math.Max(530, work.Height - 65)));
        MinimumSize = new Size(760, 560);
        MinimizeBox = false;
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 4 };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        // Espacio suficiente para los tres botones del orden general, incluido Restablecer.
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 172));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        Controls.Add(layout);
        layout.Controls.Add(new Label { Dock = DockStyle.Fill, Text = "Elija el orden general de los tres bloques y el orden de los documentos dentro de cada uno.\r\nSe respeta el orden de trabajadores del Excel y las parejas de constancia y planilla AFP pagada se mantienen juntas.", AutoSize = false }, 0, 0);
        var general = new GroupBox { Text = "ORDEN GENERAL DE LOS BLOQUES (primero a último)", Dock = DockStyle.Fill, Padding = new Padding(8), Margin = new Padding(5) };
        var generalLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
        generalLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        generalLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116));
        generalLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        _general.Dock = DockStyle.Fill; _general.IntegralHeight = false; _general.HorizontalScrollbar = true;
        Fill(_general, ThreeBlockOrderSettings.GetBlockOrder(SelectedOrder));
        generalLayout.Controls.Add(_general, 0, 0);
        var generalActions = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = Padding.Empty, Padding = new Padding(0, 2, 0, 2) };
        generalActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (int i = 0; i < 3; i++) generalActions.RowStyles.Add(new RowStyle(SizeType.Percent, 100f / 3f));
        var generalUp = new Button { Text = "↑ Subir", Dock = DockStyle.Fill, Margin = new Padding(2, 0, 0, 1) };
        var generalDown = new Button { Text = "↓ Bajar", Dock = DockStyle.Fill, Margin = new Padding(2, 0, 0, 1) };
        var generalReset = new Button { Text = "Restablecer", Dock = DockStyle.Fill, Margin = new Padding(2, 0, 0, 0) };
        generalUp.Click += (_, _) => Move(_general, -1);
        generalDown.Click += (_, _) => Move(_general, 1);
        generalReset.Click += (_, _) => Fill(_general, ThreeBlockOrderSettings.DefaultBlockOrder);
        generalActions.Controls.Add(generalUp, 0, 0); generalActions.Controls.Add(generalDown, 0, 1); generalActions.Controls.Add(generalReset, 0, 2);
        generalLayout.Controls.Add(generalActions, 1, 0);
        general.Controls.Add(generalLayout); layout.Controls.Add(general, 0, 1);
        var blocks = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
        blocks.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34));
        blocks.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 32));
        blocks.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34));
        layout.Controls.Add(blocks, 0, 2);
        AddBlock(0, "1. PAGOS", _payments, ThreeBlockOrderSettings.PaymentOrder);
        AddBlock(1, "2. DOCUMENTOS ADICIONALES", _additional, ThreeBlockOrderSettings.AdditionalOrder);
        AddBlock(2, "3. AFP PAGADA", _paid, ThreeBlockOrderSettings.PaidOrder);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        var save = new Button { Text = "Guardar todos los órdenes", Width = 205, Height = 34 };
        var cancel = new Button { Text = "Cancelar", Width = 105, Height = 34, DialogResult = DialogResult.Cancel };
        buttons.Controls.Add(save); buttons.Controls.Add(cancel); layout.Controls.Add(buttons, 0, 3);
        CancelButton = cancel; AcceptButton = save;
        save.Click += (_, _) =>
        {
            var proposed = ThreeBlockOrderSettings.Compose(_general.Items.Cast<string>(),
                _payments.Items.Cast<string>().Concat(_additional.Items.Cast<string>()).Concat(_paid.Items.Cast<string>()));
            try { ThreeBlockOrderSettings.Save(proposed); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            { MessageBox.Show(this, "No se pudo guardar el orden: " + ex.Message, "Configurar orden", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            SelectedOrder = proposed; DialogResult = DialogResult.OK; Close();
        };
        void AddBlock(int column, string title, ListBox list, string[] defaults)
        {
            var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = new Padding(5) };
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 46));
            panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            panel.Controls.Add(new Label { Text = title, Dock = DockStyle.Fill, Font = new Font(Font, FontStyle.Bold), TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            list.Dock = DockStyle.Fill; list.IntegralHeight = false; list.HorizontalScrollbar = true;
            panel.Controls.Add(list, 0, 1);
            Fill(list, SelectedOrder.Where(s => defaults.Contains(s)));
            var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
            var up = new Button { Text = "↑ Subir", Width = 59, Height = 31, Margin = new Padding(1) };
            var down = new Button { Text = "↓ Bajar", Width = 59, Height = 31, Margin = new Padding(1) };
            var reset = new Button { Text = "Restablecer", Width = 82, Height = 31, Margin = new Padding(1) };
            up.Click += (_, _) => Move(list, -1); down.Click += (_, _) => Move(list, 1); reset.Click += (_, _) => Fill(list, defaults);
            actions.Controls.Add(up); actions.Controls.Add(down); actions.Controls.Add(reset);
            panel.Controls.Add(actions, 0, 2); blocks.Controls.Add(panel, column, 0);
        }
    }
    private static void Fill(ListBox list, IEnumerable<string> items)
    {
        var values = items.Cast<object>().ToArray(); list.Items.Clear(); list.Items.AddRange(values);
        if (list.Items.Count > 0) list.SelectedIndex = 0;
    }
    private static void Move(ListBox list, int offset)
    {
        int from = list.SelectedIndex, to = from + offset;
        if (from < 0 || to < 0 || to >= list.Items.Count) return;
        object item = list.Items[from]; list.Items.RemoveAt(from); list.Items.Insert(to, item); list.SelectedIndex = to;
    }
}
