using Explorador_de_Archivo.Models;
using Explorador_de_Archivo.Services;
using Microsoft.Win32;
using System.Data;
using System.Threading.Tasks;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Explorador_de_Archivo
{
    /// <summary>
    /// Abre PDF, DOCX, PPTX, RTF y texto sin salir del explorador.
    /// </summary>
    internal static class DocumentViewer
    {
        public static void Open(string path)
        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            switch (ext)
            {
                case ".pdf":               OpenPdf(path);  break;
                case ".doc": case ".docx": OpenWord(path); break;
                case ".xls": case ".xlsx": OpenExcel(path); break;
                case ".ppt": case ".pptx": OpenPpt(path);  break;
                case ".rtf":               OpenRtf(path);  break;
                default:                   OpenText(path); break;
            }
        }

        public static void OpenText(string path)
        {
            var (form, rtb) = CreateTextViewer(path, new Font("Cascadia Code", 10f),
                wordWrap: false, RichTextBoxScrollBars.Both);
            try { rtb.Text = File.ReadAllText(path); }
            catch (Exception ex) { rtb.Text = "Error: " + ex.Message; }
            form.Show();
        }

        private static void OpenPdf(string path)
        {
            // WebView2: Edge embebido, renderiza PDF nativamente
            // NuGet: Install-Package Microsoft.Web.WebView2 (ya en csproj)
            var form = CreateViewerForm("PDF - " + Path.GetFileName(path));
            form.WindowState = FormWindowState.Maximized;
            try
            {
                var web = new Microsoft.Web.WebView2.WinForms.WebView2 { Dock = DockStyle.Fill };
                form.Controls.AddRange(new Control[] { CreateHeaderBar(path), web });
                form.Show();
                web.EnsureCoreWebView2Async().ContinueWith(_ =>
                {
                    if (web.IsDisposed) return;
                    form.BeginInvoke(() => web.Source = new Uri(path));
                });
            }
            catch
            {
                // Fallback: abrir con visor predeterminado del sistema
                var label = new Label
                {
                    Text = "WebView2 no disponible. Abriendo con el visor del sistema...",
                    ForeColor = Theme.TxtMuted,
                    Font = Theme.FontNormal,
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleCenter,
                };
                form.Controls.AddRange(new Control[] { CreateHeaderBar(path), label });
                form.Show();
                System.Diagnostics.Process.Start(
                    new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
            }
        }

        
        private static void OpenExcel(string path)
        {
            var form = CreateViewerForm("Excel - " + Path.GetFileName(path));
            form.Size = new Size(1100, 700);
            var grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Theme.BgMain,
                ForeColor = Theme.TxtMain,
                BorderStyle = BorderStyle.None,
                AllowUserToAddRows = false,
                ReadOnly = true,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells,
            };
            grid.DefaultCellStyle.BackColor = Theme.BgMain;
            grid.DefaultCellStyle.ForeColor = Theme.TxtMain;
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(0, 120, 212);
            grid.ColumnHeadersDefaultCellStyle.BackColor = Theme.BgPanel;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Theme.TxtMain;
            grid.EnableHeadersVisualStyles = false;

            try { LoadExcelToGrid(path, grid); }
            catch (Exception ex)
            {
                var label = new Label
                { Text = "Error al leer Excel: " + ex.Message + "\n\n(Recomendacion: instala 'Microsoft.Data.SqlClient' o usa el convertidor para pasar a CSV)",
                  ForeColor = Theme.TxtMuted, Font = Theme.FontNormal,
                  Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter };
                form.Controls.AddRange(new Control[] { CreateHeaderBar(path), label });
                form.Show();
                return;
            }
            form.Controls.AddRange(new Control[] { CreateHeaderBar(path), grid });
            form.Show();
        }

        private static void LoadExcelToGrid(string path, DataGridView grid)
        {
            // Lectura simple de XLSX: extrae texto del sheet1.xml + sharedStrings.xml
            using var zip = System.IO.Compression.ZipFile.OpenRead(path);
            var sharedStrings = ReadSharedStrings(zip);
            var sheetEntry = zip.Entries.FirstOrDefault(e =>
                e.FullName.StartsWith("xl/worksheets/sheet") && e.FullName.EndsWith(".xml"));
            if (sheetEntry == null) { grid.Columns.Add("vacio", "Vacio"); return; }

            using var reader = new StreamReader(sheetEntry.Open());
            var xml = reader.ReadToEnd();
            var rows = new List<List<string>>();
            int maxCols = 0;

            foreach (Match row in Regex.Matches(xml, @"<row[^>]*>(.*?)</row>", RegexOptions.Singleline))
            {
                var cells = new List<string>();
                foreach (Match cell in Regex.Matches(row.Groups[1].Value, @"<c[^>]*(?:\s+t=""([^""]*)"")?[^>]*>(.*?)</c>", RegexOptions.Singleline))
                {
                    var type = cell.Groups[1].Value;
                    var val  = Regex.Match(cell.Groups[2].Value, @"<v>([^<]*)</v>").Groups[1].Value;
                    if (type == "s" && int.TryParse(val, out var idx) && idx < sharedStrings.Count)
                        val = sharedStrings[idx];
                    else if (type == "inlineStr")
                        val = Regex.Match(cell.Groups[2].Value, @"<t[^>]*>([^<]*)</t>").Groups[1].Value;
                    cells.Add(System.Net.WebUtility.HtmlDecode(val));
                }
                rows.Add(cells);
                if (cells.Count > maxCols) maxCols = cells.Count;
            }

            for (int i = 0; i < maxCols; i++)
                grid.Columns.Add("c" + i, ((char)('A' + i)).ToString());
            foreach (var r in rows)
            {
                var arr = new object[maxCols];
                for (int i = 0; i < r.Count && i < maxCols; i++) arr[i] = r[i];
                grid.Rows.Add(arr);
            }
        }

        private static List<string> ReadSharedStrings(System.IO.Compression.ZipArchive zip)
        {
            var result = new List<string>();
            var entry  = zip.GetEntry("xl/sharedStrings.xml");
            if (entry == null) return result;
            using var reader = new StreamReader(entry.Open());
            var xml = reader.ReadToEnd();
            foreach (Match m in Regex.Matches(xml, @"<si[^>]*>(.*?)</si>", RegexOptions.Singleline))
            {
                var text = string.Concat(Regex.Matches(m.Groups[1].Value, @"<t[^>]*>([^<]*)</t>")
                    .Cast<Match>().Select(x => System.Net.WebUtility.HtmlDecode(x.Groups[1].Value)));
                result.Add(text);
            }
            return result;
        }

        private static void OpenWord(string path)
        {
            var (form, rtb) = CreateTextViewer(path, new Font("Segoe UI", 10.5f),
                wordWrap: true, RichTextBoxScrollBars.Vertical);
            try { rtb.Text = ExtractDocxText(path); }
            catch (Exception ex) { rtb.Text = "Error: " + ex.Message; }
            form.Show();
        }

        private static void OpenPpt(string path)
        {
            var (form, rtb) = CreateTextViewer(path, new Font("Segoe UI", 10.5f),
                wordWrap: true, RichTextBoxScrollBars.Vertical);
            try { rtb.Text = ExtractPptText(path); }
            catch (Exception ex) { rtb.Text = "Error: " + ex.Message; }
            form.Show();
        }

        private static void OpenRtf(string path)
        {
            var (form, rtb) = CreateTextViewer(path, new Font("Segoe UI", 10.5f),
                wordWrap: true, RichTextBoxScrollBars.Vertical);
            try { rtb.LoadFile(path, RichTextBoxStreamType.RichText); }
            catch (Exception ex) { rtb.Text = "Error: " + ex.Message; }
            form.Show();
        }

        private static (Form form, RichTextBox rtb) CreateTextViewer(
            string path, Font font, bool wordWrap, RichTextBoxScrollBars scrollBars)
        {
            var form = CreateViewerForm(Path.GetFileName(path));
            var rtb  = new RichTextBox
            { Dock = DockStyle.Fill, ReadOnly = true, BackColor = Theme.BgControl,
              ForeColor = Theme.TxtMain, Font = font, BorderStyle = BorderStyle.None,
              WordWrap = wordWrap, ScrollBars = scrollBars };
            form.Controls.AddRange(new Control[] { CreateHeaderBar(path), rtb });
            return (form, rtb);
        }

        private static Form CreateViewerForm(string title)
        {
            var form = new Form
            {
                Text          = title,
                Size          = new Size(1100, 800),
                MinimumSize   = new Size(600, 400),
                BackColor     = Theme.BgMain,
                StartPosition = FormStartPosition.CenterScreen,
                WindowState   = FormWindowState.Maximized,
            };
            Theme.ApplyForm(form);
            return form;
        }

        private static FlowLayoutPanel CreateHeaderBar(string path)
        {
            var bar = new FlowLayoutPanel
            { Dock = DockStyle.Top, Height = 38, BackColor = Theme.BgPanel,
              Padding = new Padding(8, 4, 0, 0) };
            bar.Controls.Add(new Label
            { Text = Path.GetFileName(path), ForeColor = Theme.TxtMain,
              Font = Theme.FontBold, AutoSize = true });
            return bar;
        }

        private static void ForceBrowserIE11()
        {
            try
            {
                var exe = System.Diagnostics.Process.GetCurrentProcess().ProcessName + ".exe";
                using var key = Registry.CurrentUser.CreateSubKey(
                    @"SOFTWARE\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION");
                key?.SetValue(exe, 11001, RegistryValueKind.DWord);
            }
            catch { }
        }

        private static string ExtractDocxText(string path)
        {
            using var zip   = System.IO.Compression.ZipFile.OpenRead(path);
            var entry       = zip.GetEntry("word/document.xml");
            if (entry == null) return "No se pudo leer el contenido.";
            using var reader = new StreamReader(entry.Open());
            var xml = reader.ReadToEnd();
            xml = Regex.Replace(xml, @"<w:p[ >]", "\r\n");
            xml = Regex.Replace(xml, @"<[^>]+>", "");
            return System.Net.WebUtility.HtmlDecode(xml).Trim();
        }

        private static string ExtractPptText(string path)
        {
            using var zip = System.IO.Compression.ZipFile.OpenRead(path);
            var sb        = new System.Text.StringBuilder();
            int slide     = 1;
            foreach (var entry in zip.Entries
                .Where(e => e.FullName.StartsWith("ppt/slides/slide") && e.FullName.EndsWith(".xml"))
                .OrderBy(e => e.FullName))
            {
                using var reader = new StreamReader(entry.Open());
                var xml  = reader.ReadToEnd();
                xml = Regex.Replace(xml, @"<[^>]+>", " ");
                sb.AppendLine("-- Diapositiva " + slide++ + " --");
                sb.AppendLine(Regex.Replace(xml, @"\s+", " ").Trim());
                sb.AppendLine();
            }
            return sb.Length > 0 ? sb.ToString() : "Sin texto extraible.";
        }
    }

    /// <summary>
    /// Visor de base de datos multi-motor.
    /// Conecta automáticamente a los motores configurados en DatabaseConfig.
    /// Para activar SQL Server: llena los campos en DatabaseConfig.cs
    /// </summary>
    public class DatabaseViewerForm : Form
    {
        private readonly DatabaseService _localDb;
        private DataGridView _grid        = null!;
        private Label        _statusLabel = null!;
        private TabControl   _tabs        = null!;
        private RichTextBox  _sqlBox      = null!, _sqlOutput = null!;
        private string       _activeEngine = "sqlite";

        public DatabaseViewerForm(DatabaseService localDb)
        {
            _localDb = localDb;
            Theme.ApplyForm(this);
            Text        = "Base de Datos";
            Size        = new Size(1200, 750);
            MinimumSize = new Size(900, 600);
            BuildUI();
            AutoConnectAll();
        }

        private void BuildUI()
        {
            Controls.AddRange(new Control[] { BuildEngineBar(), BuildTabs() });
        }

        // ── Barra de motores disponibles ──────────────────────────

        private FlowLayoutPanel BuildEngineBar()
        {
            var bar = new FlowLayoutPanel
            { Dock = DockStyle.Top, Height = 44, BackColor = Theme.BgPanel,
              Padding = new Padding(8, 7, 0, 0) };

            _statusLabel = new Label
            { ForeColor = Theme.TxtMuted, Font = Theme.FontSmall,
              AutoSize = true, TextAlign = ContentAlignment.MiddleLeft };

            bar.Controls.AddRange(new Control[]
            {
                EngineButton("SQLite (local)",    "sqlite",    true),
                EngineButton("SQL Server",        "sqlserver", DatabaseConfig.SqlServer.IsConfigured),
                _statusLabel,
            });
            return bar;
        }

        private Button EngineButton(string label, string engine, bool available)
        {
            var btn = Theme.FlatBtn(label, 130, 28);
            btn.Enabled = available;
            if (!available) btn.Text += " (pendiente)";
            btn.Click += (_, _) => { _activeEngine = engine; LoadEngine(engine); };
            return btn;
        }

        // ── Tabs ──────────────────────────────────────────────────

        private TabControl BuildTabs()
        {
            _tabs = new TabControl { Dock = DockStyle.Fill };
            _tabs.TabPages.Add(BuildRecordsTab());
            _tabs.TabPages.Add(BuildSqlTab());
            _tabs.TabPages.Add(BuildChartTab());
            return _tabs;
        }

        private Panel? _chartCanvas;

        private TabPage BuildChartTab()
        {
            var tab = new TabPage { Text = "📊 Gráfica por extensión", BackColor = Theme.BgMain };
            _chartCanvas = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BgMain };
            _chartCanvas.Paint += (_, e) => DrawTypeChart(e.Graphics, _chartCanvas.Size);
            tab.Controls.Add(_chartCanvas);

            // Refrescar cuando el usuario cambie a esta pestaña
            _tabs.SelectedIndexChanged += (_, _) =>
            {
                if (_tabs.SelectedTab == tab) _chartCanvas?.Invalidate();
            };
            return tab;
        }

        private void DrawTypeChart(Graphics g, Size size)
        {
            g.Clear(Theme.BgMain);
            var counts = CountRecordsByCategory();
            if (counts.Count == 0)
            {
                using var br = new SolidBrush(Theme.TxtMuted);
                g.DrawString("Sin registros en la base de datos.", Theme.FontNormal, br, 40, 40);
                return;
            }
            var sorted = counts.OrderByDescending(x => x.Value).Take(12).ToList();
            int maxVal = sorted.Max(x => x.Value);
            int pad    = 70;
            int barW   = Math.Max(40, (size.Width - pad * 2) / sorted.Count);
            int chartH = size.Height - 120;

            using var titleFont = new Font("Segoe UI", 12f, FontStyle.Bold);
            using var titleBr   = new SolidBrush(Theme.TxtMain);
            g.DrawString("Archivos en BD por extension (.mp4, .pdf, .jpg, etc.)",
                titleFont, titleBr, pad, 12);

            var palette = new[]
            {
                Color.FromArgb(0,120,212),   Color.FromArgb(48,201,106),
                Color.FromArgb(255,140,0),   Color.FromArgb(220,50,50),
                Color.FromArgb(150,100,220), Color.FromArgb(0,180,200),
                Color.FromArgb(255,200,0),   Color.FromArgb(100,180,100),
            };
            using var vFont  = new Font("Segoe UI", 10f, FontStyle.Bold);
            using var lFont  = new Font("Segoe UI", 9f);
            using var vBr    = new SolidBrush(Theme.TxtMain);
            using var lBr    = new SolidBrush(Theme.TxtMuted);
            for (int i = 0; i < sorted.Count; i++)
            {
                var kv  = sorted[i];
                int h   = maxVal > 0 ? (int)((double)kv.Value / maxVal * chartH) : 4;
                int x   = pad + i * barW;
                int y   = 50 + chartH - h;
                var col = palette[i % palette.Length];
                using var fill = new SolidBrush(Color.FromArgb(210, col));
                using var bord = new Pen(col, 1);
                g.FillRectangle(fill, x, y, barW - 10, h);
                g.DrawRectangle(bord, x, y, barW - 10, h);
                g.DrawString(kv.Value.ToString(), vFont, vBr, x + 4, y - 20);
                var sf = new StringFormat { Alignment = StringAlignment.Center,
                                            Trimming = StringTrimming.EllipsisCharacter };
                g.DrawString(kv.Key, lFont, lBr,
                    new RectangleF(x, 50 + chartH + 8, barW - 4, 30), sf);
            }
            using var basePen = new Pen(Color.FromArgb(60, 60, 80), 1);
            g.DrawLine(basePen, pad - 5, 50 + chartH, size.Width - pad + 5, 50 + chartH);
        }

        private Dictionary<string, int> CountRecordsByCategory()
        {
            // Cuenta por extension real del archivo (.mp4, .pdf, .jpg, etc.)
            // Extrae la ruta del campo Notes "Ruta: ... | ..."
            var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var r in _localDb.GetAll())
                {
                    var ext = ExtractExtensionFromRecord(r);
                    result[ext] = result.TryGetValue(ext, out var v) ? v + 1 : 1;
                }
            }
            catch { }
            return result;
        }

        private static string ExtractExtensionFromRecord(DatabaseRecord r)
        {
            // Intento 1: extension del campo Name (si tiene una)
            var extFromName = Path.GetExtension(r.Name).ToLowerInvariant();
            if (!string.IsNullOrEmpty(extFromName)) return extFromName;

            // Intento 2: parsear la ruta dentro de Notes "Ruta: C:\... | Tamano: ..."
            if (!string.IsNullOrEmpty(r.Notes))
            {
                var match = System.Text.RegularExpressions.Regex.Match(
                    r.Notes, @"Ruta:\s*([^|]+)");
                if (match.Success)
                {
                    var ext = Path.GetExtension(match.Groups[1].Value.Trim()).ToLowerInvariant();
                    if (!string.IsNullOrEmpty(ext)) return ext;
                }
            }

            // Fallback: usar categoria
            return string.IsNullOrEmpty(r.Category) ? "(sin ext)" : r.Category;
        }

        private TabPage BuildRecordsTab()
        {
            var tab = new TabPage { Text = "📋 Registros", BackColor = Theme.BgMain };
            _grid = Theme.Grid(); _grid.Dock = DockStyle.Fill;

            var toolbar = new FlowLayoutPanel
            { Dock = DockStyle.Top, Height = 40, BackColor = Theme.BgPanel,
              Padding = new Padding(6, 6, 0, 0) };

            var restoreBtn = Theme.AccentBtn("♻ Recuperar archivo", 180, 28);
            restoreBtn.Click += (_, _) => RestoreSelectedFile();

            var deleteBtn = Theme.FlatBtn("🗑 Eliminar registro", 170, 28);
            deleteBtn.Click += (_, _) => DeleteSelectedRecord();

            var refreshBtn = Theme.FlatBtn("🔄 Actualizar", 120, 28);
            refreshBtn.Click += (_, _) => LoadEngine(_activeEngine);

            toolbar.Controls.AddRange(new Control[] { restoreBtn, deleteBtn, refreshBtn });
            tab.Controls.Add(_grid);
            tab.Controls.Add(toolbar);
            return tab;
        }

        /// <summary>
        /// Restaura el archivo respaldado en la base de datos al disco.
        /// Lee el campo FileData (base64) y lo escribe en la ruta original o donde elija el usuario.
        /// </summary>
        private void RestoreSelectedFile()
        {
            if (_grid.CurrentRow == null) return;
            if (_grid.CurrentRow.DataBoundItem is not DatabaseRecord record)
            {
                MessageBox.Show("Selecciona un registro válido.");
                return;
            }

            if (string.IsNullOrEmpty(record.FileData))
            {
                MessageBox.Show("Este registro no tiene archivo respaldado (solo metadatos).",
                    "Sin contenido", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                var bytes = System.Convert.FromBase64String(record.FileData);
                var savePath = Explorador_de_Archivo.Forms.FilePicker.Save(defaultName: record.Name);
                if (savePath == null) return;
                File.WriteAllBytes(savePath, bytes);
                MessageBox.Show("✓ Archivo restaurado:" + savePath, "Recuperado",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al restaurar: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedRecord()
        {
            if (_grid.CurrentRow == null) return;
            if (_grid.CurrentRow.DataBoundItem is not DatabaseRecord record) return;
            if (MessageBox.Show($"¿Eliminar el registro '{record.Name}'?", "Confirmar",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            _localDb.Delete(record.Id);
            _grid.DataSource = _localDb.GetAll();
        }

        private TabPage BuildSqlTab()
        {
            var tab   = new TabPage { Text = "💻 Consola SQL", BackColor = Theme.BgMain };
            var split = new SplitContainer
            { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal,
              SplitterDistance = 180, SplitterWidth = 4, BackColor = Theme.Border };

            var sqlBar = new FlowLayoutPanel
            { Dock = DockStyle.Top, Height = 36, BackColor = Theme.BgPanel,
              Padding = new Padding(6, 4, 0, 0) };
            var runBtn = Theme.AccentBtn("Ejecutar", 100, 28);
            runBtn.Click += (_, _) => ExecuteSql();
            sqlBar.Controls.Add(runBtn);

            _sqlBox = Theme.RichBox(false);
            _sqlBox.Dock = DockStyle.Fill;
            _sqlBox.Text = "SELECT TOP 50 id, nombre, ruta, extension, tamano, fecha FROM archivos ORDER BY id;";
            split.Panel1.Controls.AddRange(new Control[] { sqlBar, _sqlBox });

            _sqlOutput = Theme.RichBox(true);
            _sqlOutput.Dock = DockStyle.Fill;
            split.Panel2.Controls.Add(_sqlOutput);

            tab.Controls.Add(split);
            return tab;
        }

        // ── Conexión automática ───────────────────────────────────

        private void AutoConnectAll()
        {
            LoadSqlite();
            if (DatabaseConfig.SqlServer.IsConfigured)
                Task.Run(() => TestConnection("sqlserver", DatabaseConfig.SqlServer.ConnectionString));
        }

        private void LoadEngine(string engine)
        {
            switch (engine)
            {
                case "sqlite":    LoadSqlite();                                                         break;
                case "sqlserver": LoadExternal(DatabaseConfig.SqlServer.ConnectionString, "sqlserver"); break;
            }
        }

        private void LoadSqlite()
        {
            try
            {
                _grid.DataSource = _localDb.GetAll();
                ShowStatus("✓ SQLite — " + _localDb.GetAll().Count + " registros", success: true);
            }
            catch (Exception ex) { ShowStatus("Error SQLite: " + ex.Message, success: false); }
        }

        private void LoadExternal(string connStr, string engine)
        {
            ShowStatus("Conectando...", success: true);
            Task.Run(() =>
            {
                try
                {
                    var table = QueryToDataTable(connStr, engine,
                        "SELECT id, nombre, ruta, extension, tamano, fecha FROM archivos ORDER BY id");
                    BeginInvoke(() =>
                    {
                        _grid.DataSource = table;
                        ShowStatus("✓ Conectado — " + table.Rows.Count + " registro(s) en archivos", success: true);
                    });
                }
                catch (Exception ex) { BeginInvoke(() => ShowStatus("Error: " + ex.Message, success: false)); }
            });
        }

        private void TestConnection(string engine, string connStr)
        {
            try { QueryToDataTable(connStr, engine, "SELECT 1"); }
            catch { /* silencioso — el botón ya muestra "pendiente" */ }
        }

        private void ExecuteSql()
        {
            if (_activeEngine == "sqlite")
            {
                _sqlOutput.Text = _localDb.RunSql(_sqlBox.Text);
                return;
            }
            var connStr = DatabaseConfig.SqlServer.ConnectionString;

            Task.Run(() =>
            {
                try
                {
                    var result = QueryToDataTable(connStr, _activeEngine, _sqlBox.Text);
                    BeginInvoke(() => _sqlOutput.Text = DataTableToText(result));
                }
                catch (Exception ex) { BeginInvoke(() => _sqlOutput.Text = "ERROR: " + ex.Message); }
            });
        }

        // ── Helpers de query ─────────────────────────────────────

        private static System.Data.DataTable QueryToDataTable(
            string connStr, string engine, string sql)
        {
            var table = new System.Data.DataTable();
            switch (engine)
            {
                case "sqlserver":
                    using (var conn = new Microsoft.Data.SqlClient.SqlConnection(connStr))
                    using (var cmd  = new Microsoft.Data.SqlClient.SqlCommand(sql, conn))
                    { conn.Open(); table.Load(cmd.ExecuteReader()); }
                    break;
            }
            return table;
        }

        private static string DataTableToText(System.Data.DataTable table)
        {
            var sb = new System.Text.StringBuilder();
            foreach (System.Data.DataColumn col in table.Columns)
                sb.Append(col.ColumnName.PadRight(20));
            sb.AppendLine();
            sb.AppendLine(new string('-', table.Columns.Count * 20));
            foreach (System.Data.DataRow row in table.Rows)
            {
                foreach (var val in row.ItemArray)
                    sb.Append((val?.ToString() ?? "").PadRight(20));
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private void ShowStatus(string msg, bool success)
        {
            _statusLabel.ForeColor = success ? Theme.Green : Theme.Red;
            _statusLabel.Text      = msg;
        }
    }


    /// <summary>Grafica de barras con tipos de archivo en la carpeta actual.</summary>
    public class StatisticsForm : Form
    {
        private readonly string _folder;
        private readonly Dictionary<string, int> _counts;

        public StatisticsForm(string folder)
        {
            _folder = folder;
            _counts = CountByExtension(folder);
            Theme.ApplyForm(this);
            Text = "Estadisticas - " + folder;
            Size = new Size(860, 580);
            BuildUI();
        }

        private static Dictionary<string, int> CountByExtension(string folder)
        {
            var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var file in Directory.GetFiles(folder))
                {
                    var ext = Path.GetExtension(file).ToLowerInvariant();
                    if (string.IsNullOrEmpty(ext)) ext = "(sin ext)";
                    result[ext] = result.TryGetValue(ext, out var v) ? v + 1 : 1;
                }
            }
            catch { }
            return result;
        }

        private void BuildUI()
        {
            var panel = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BgMain };
            panel.Paint += (_, e) => DrawChart(e.Graphics, panel.Size);
            Controls.AddRange(new Control[] { BuildHeader(), panel });
        }

        private FlowLayoutPanel BuildHeader()
        {
            var bar = new FlowLayoutPanel
            { Dock = DockStyle.Top, Height = 38, BackColor = Theme.BgPanel,
              Padding = new Padding(8, 5, 0, 0) };
            bar.Controls.Add(new Label
            { Text = "Archivos en: " + _folder, ForeColor = Theme.TxtMuted,
              Font = Theme.FontSmall, AutoSize = true });
            return bar;
        }

        private void DrawChart(Graphics g, Size size)
        {
            g.Clear(Theme.BgMain);
            if (_counts.Count == 0)
            { using var b = new SolidBrush(Theme.TxtMuted); g.DrawString("Sin archivos.", Theme.FontNormal, b, 40, 40); return; }
            var sorted  = _counts.OrderByDescending(x => x.Value).Take(15).ToList();
            int maxVal  = sorted.Max(x => x.Value);
            int pad     = 60, barW = Math.Max(30, (size.Width - pad * 2) / sorted.Count), chartH = size.Height - 100;
            for (int i = 0; i < sorted.Count; i++) DrawBar(g, sorted[i], i, barW, chartH, maxVal, pad);
            using var pen = new Pen(Color.FromArgb(60, 60, 80), 1);
            g.DrawLine(pen, pad - 5, 20 + chartH, size.Width - pad + 5, 20 + chartH);
        }

        private static void DrawBar(Graphics g, KeyValuePair<string, int> kv,
            int i, int barW, int chartH, int maxVal, int pad)
        {
            var cols = new[] { Color.FromArgb(0,120,212), Color.FromArgb(48,201,106),
                               Color.FromArgb(255,140,0), Color.FromArgb(220,50,50),
                               Color.FromArgb(150,100,220), Color.FromArgb(0,180,200) };
            int h = maxVal > 0 ? (int)((double)kv.Value / maxVal * chartH) : 4;
            int x = pad + i * barW, y = 20 + chartH - h;
            var col = cols[i % cols.Length];
            using var fill = new SolidBrush(Color.FromArgb(210, col));
            using var bord = new Pen(col, 1);
            using var vb   = new SolidBrush(Theme.TxtMain);
            using var lb   = new SolidBrush(Theme.TxtMuted);
            using var vf   = new Font("Segoe UI", 9f, FontStyle.Bold);
            using var lf   = new Font("Segoe UI", 8f);
            g.FillRectangle(fill, x, y, barW - 6, h); g.DrawRectangle(bord, x, y, barW - 6, h);
            g.DrawString(kv.Value.ToString(), vf, vb, x + 2, y - 18);
            var sf = new StringFormat { Alignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter };
            g.DrawString(kv.Key, lf, lb, new RectangleF(x, chartH + 28, barW - 2, 20), sf);
        }
    }

    /// <summary>Exporta los metadatos de un archivo a la base de datos seleccionada.</summary>
    public class DatabaseExportForm : Form
    {
        private readonly FileItem        _item;
        private readonly DatabaseService _db;
        private readonly Action?         _onInserted;   // callback para refrescar el grid tras insertar
        private ComboBox _engine = null!;
        private TextBox  _host   = null!, _port = null!, _user = null!,
                         _dbBox  = null!, _pass  = null!;
        private Label    _status = null!;

        private static readonly string[] DefaultPorts = { "", "1433" };

        public DatabaseExportForm(FileItem item, DatabaseService db, Action? onInserted = null)
        {
            _item = item; _db = db; _onInserted = onInserted;
            Theme.ApplyForm(this);
            Text = "Exportar a Base de Datos";
            Size = new Size(460, 420);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BuildUI();
        }

        private void BuildUI()
        {
            var layout = new TableLayoutPanel
            { Dock = DockStyle.Fill, ColumnCount = 1,
              Padding = new Padding(18, 14, 18, 14), BackColor = Theme.BgMain };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            AddEngineRow(layout);
            AddField(layout, "Servidor", ref _host!, "localhost");
            AddField(layout, "Puerto",   ref _port!, "");
            AddField(layout, "Base de datos", ref _dbBox!, "ExploradorDB");
            AddField(layout, "Usuario",  ref _user!, "root");
            layout.Controls.Add(new Label { Text = "Contrasena", ForeColor = Theme.TxtMuted, Font = Theme.FontSmall, AutoSize = true });
            _pass = Theme.TextBox(false, 28); _pass.PasswordChar = '?'; _pass.Dock = DockStyle.Fill;
            layout.Controls.Add(_pass);
            _status = new Label { ForeColor = Theme.Green, Font = Theme.FontSmall, AutoSize = true };
            var row = new FlowLayoutPanel { AutoSize = true, BackColor = Color.Transparent };
            var btn = Theme.AccentBtn("Exportar", 120, 32); btn.Click += (_, _) => Export();
            row.Controls.AddRange(new Control[] { btn, _status });
            layout.Controls.Add(row);
            Controls.Add(layout);
            _engine.SelectedIndexChanged += (_, _) => _port.Text = DefaultPorts[Math.Min(_engine.SelectedIndex, 3)];
        }

        private void AddEngineRow(TableLayoutPanel layout)
        {
            layout.Controls.Add(new Label { Text = "Motor", ForeColor = Theme.TxtMuted, Font = Theme.FontSmall, AutoSize = true });
            _engine = Theme.ComboBox(); _engine.Dock = DockStyle.Fill;
            _engine.Items.AddRange(new object[] { "SQLite (local)", "SQL Server" });
            _engine.SelectedIndex = 0;
            layout.Controls.Add(_engine);
        }

        private static void AddField(TableLayoutPanel layout, string label, ref TextBox field, string def)
        {
            layout.Controls.Add(new Label { Text = label, ForeColor = Theme.TxtMuted, Font = Theme.FontSmall, AutoSize = true });
            field = Theme.TextBox(false, 28); field.Text = def; field.Dock = DockStyle.Fill;
            layout.Controls.Add(field);
        }

        private void Export()
        {
            if (_engine.SelectedIndex == 0)
            {
                // Respaldar contenido del archivo en base64 (funciona para CUALQUIER tipo:
                // documentos, videos, audio, imagenes, ejecutables, etc.)
                string fileData = "";
                try
                {
                    if (File.Exists(_item.FullPath))
                    {
                        var bytes = File.ReadAllBytes(_item.FullPath);
                        // Limite: 100 MB para evitar bloquear la UI con archivos enormes
                        if (bytes.Length <= 100 * 1024 * 1024)
                            fileData = System.Convert.ToBase64String(bytes);
                    }
                }
                catch (Exception ex)
                {
                    _status.ForeColor = Theme.Red;
                    _status.Text = "Error al leer archivo: " + ex.Message;
                    return;
                }

                _db.Insert(new DatabaseRecord
                {
                    Name     = _item.Name,
                    Category = _item.KindText,
                    Notes    = "Ruta: " + _item.FullPath + " | Tamano: " + _item.SizeText,
                    FileData = fileData,
                });

                _status.ForeColor = Theme.Green;
                if (fileData.Length > 0)
                {
                    double mb = fileData.Length * 0.75 / (1024.0 * 1024.0);
                    _status.Text = "✓ Guardado con respaldo (" + mb.ToString("F1") + " MB)";
                }
                else
                {
                    _status.Text = "✓ Guardado (solo metadatos - archivo muy grande o no accesible)";
                }
                _onInserted?.Invoke();
            }
            else
            {
                // SQL Server: INSERT en tabla "archivos" con las columnas requeridas
                var connStr = BuildConnectionString();
                if (string.IsNullOrWhiteSpace(connStr)) { _status.Text = "Completa los campos."; return; }
                try
                {
                    // Leer bytes del archivo para respaldarlo
                    byte[] fileBytes = Array.Empty<byte>();
                    if (File.Exists(_item.FullPath))
                    {
                        try
                        {
                            var temp = File.ReadAllBytes(_item.FullPath);
                            if (temp.Length <= 100 * 1024 * 1024) fileBytes = temp;
                        }
                        catch { }
                    }

                    using var conn = new Microsoft.Data.SqlClient.SqlConnection(connStr);
                    conn.Open();

                    // Crear tabla si no existe (con columna BLOB para el archivo)
                    using (var create = new Microsoft.Data.SqlClient.SqlCommand(
                        "IF NOT EXISTS (SELECT * FROM sysobjects WHERE name='archivos') " +
                        "CREATE TABLE archivos (" +
                        "id INT IDENTITY(1,1) PRIMARY KEY," +
                        "nombre NVARCHAR(255), ruta NVARCHAR(500), extension NVARCHAR(20)," +
                        "tamano BIGINT, fecha DATETIME, contenido VARBINARY(MAX))", conn))
                        create.ExecuteNonQuery();

                    const string sql = @"
INSERT INTO archivos
    (nombre, ruta, extension, tamano, fecha, contenido)
VALUES
    (@nombre, @ruta, @extension, @tamano, @fecha, @contenido)";
                    using var cmd = new Microsoft.Data.SqlClient.SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@nombre",    _item.Name);
                    cmd.Parameters.AddWithValue("@ruta",      _item.FullPath);
                    cmd.Parameters.AddWithValue("@extension", _item.Extension ?? "");
                    cmd.Parameters.AddWithValue("@tamano",    _item.SizeBytes);
                    cmd.Parameters.AddWithValue("@fecha",     DateTime.Now);
                    cmd.Parameters.AddWithValue("@contenido", fileBytes);
                    cmd.ExecuteNonQuery();
                    _status.ForeColor = Theme.Green;
                    _status.Text = "✓ Guardado en SQL Server (archivos)";
                    // Auto-refrescar el DataGridView llamando al método de carga
                    _onInserted?.Invoke();
                }
                catch (Exception ex)
                {
                    _status.ForeColor = Theme.Red;
                    _status.Text = "Error: " + ex.Message;
                }
            }
        }

        private string BuildConnectionString() => _engine.SelectedIndex switch
        {
            1 => "Server=" + _host.Text + "," + _port.Text + ";Database=" + _dbBox.Text + ";User Id=" + _user.Text + ";Password=" + _pass.Text + ";TrustServerCertificate=True;",
            _ => ""
        };
    }
}
