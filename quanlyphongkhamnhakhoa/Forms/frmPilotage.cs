using System;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace PKNK_CNPM.Forms
{
    public class FormPilotage : Form
    {
        private readonly DataGridView _allTenantsGrid;
        private readonly DataGridView _arrearsGrid;
        private readonly TextBox _tenantSearch;
        private readonly TextBox _arrearsSearch;
        private readonly Label _tenantCountValue;
        private readonly Label _arrearsCountValue;
        private readonly Label _totalValue;
        private readonly Label _statusLabel;
        private readonly TableLayoutPanel _detailsLayout;
        private readonly ComboBox _geranceFilter;
        private readonly Chart _arrearsChart;
        private readonly Chart _financialChart;
        private readonly Button _refreshButton;
        private DataTable _tenants;
        private DataTable _arrears;
        private CancellationTokenSource _loadCancellation;
        private bool _isLoading;
        private bool _isBindingGeranceFilter;

        public FormPilotage()
        {
            Text = "Pilotage immobilier";
            BackColor = Color.FromArgb(245, 248, 250);
            Font = new Font("Segoe UI", 9F);
            MinimumSize = new Size(760, 520);

            TabControl tabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Padding = new Point(14, 6),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            Controls.Add(tabs);

            TabPage overviewPage = CreatePage("Vue d'ensemble");
            TabPage tenantsPage = CreatePage("Locataires");
            TabPage arrearsPage = CreatePage("Suivi des impayés");
            TabPage detailsPage = CreatePage("Fiche détaillée");
            tabs.TabPages.AddRange(new[] { overviewPage, tenantsPage, arrearsPage, detailsPage });

            FlowLayoutPanel summaryCards = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 142,
                Padding = new Padding(12),
                WrapContents = true,
                AutoScroll = true,
                BackColor = Color.FromArgb(245, 248, 250)
            };
            _tenantCountValue = AddSummaryCard(summaryCards, "LOCATAIRES / LOGEMENTS", "--");
            _arrearsCountValue = AddSummaryCard(summaryCards, "DOSSIERS AVEC IMPAYÉ", "--");
            _totalValue = AddSummaryCard(summaryCards, "TOTAL ENREGISTRÉ", "--");

            _statusLabel = new Label
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 8, 12, 4),
                ForeColor = Color.FromArgb(71, 85, 105),
                Text = "Les retards reprennent la valeur existante dans le champ impy. Aucun montant d'impayé n'est recalculé ici.",
                TextAlign = ContentAlignment.MiddleLeft
            };
            _arrearsChart = CreateArrearsChart();
            _financialChart = CreateFinancialChart();
            _geranceFilter = CreateGeranceFilter();
            _geranceFilter.SelectedIndexChanged += (sender, e) =>
            {
                if (!_isBindingGeranceFilter)
                {
                    UpdateOverview();
                }
            };

            TableLayoutPanel overviewLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 4,
                BackColor = Color.White,
                Padding = new Padding(0)
            };
            overviewLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            overviewLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            overviewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 54F));
            overviewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 142F));
            overviewLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            overviewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            Panel geranceFilterBar = CreateGeranceFilterBar(_geranceFilter);
            overviewLayout.Controls.Add(geranceFilterBar, 0, 0);
            overviewLayout.SetColumnSpan(geranceFilterBar, 2);
            overviewLayout.Controls.Add(summaryCards, 0, 1);
            overviewLayout.SetColumnSpan(summaryCards, 2);
            overviewLayout.Controls.Add(_arrearsChart, 0, 2);
            overviewLayout.Controls.Add(_financialChart, 1, 2);
            overviewLayout.Controls.Add(_statusLabel, 0, 3);
            overviewLayout.SetColumnSpan(_statusLabel, 2);
            overviewPage.Controls.Add(overviewLayout);

            _allTenantsGrid = CreateGrid();
            _tenantSearch = CreateSearchBox("Rechercher par code, gérance, locataire ou adresse...");
            tenantsPage.Controls.Add(CreateSearchBar(_tenantSearch, "Locataires enregistrés"));
            tenantsPage.Controls.Add(_allTenantsGrid);

            _arrearsGrid = CreateGrid();
            _arrearsSearch = CreateSearchBox("Rechercher dans les dossiers en retard...");
            arrearsPage.Controls.Add(CreateSearchBar(_arrearsSearch, "Suivi des valeurs d'impayé enregistrées"));
            arrearsPage.Controls.Add(_arrearsGrid);

            _detailsLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Padding = new Padding(24),
                BackColor = Color.White
            };
            _detailsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190));
            _detailsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            detailsPage.Controls.Add(_detailsLayout);
            SetDetails(null);

            _tenantSearch.TextChanged += (sender, e) => ApplyTenantFilter();
            _arrearsSearch.TextChanged += (sender, e) => ApplyArrearsFilter();
            _allTenantsGrid.SelectionChanged += TenantSelectionChanged;
            _arrearsGrid.SelectionChanged += TenantSelectionChanged;

            Panel toolbar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 48,
                BackColor = Color.White
            };
            _refreshButton = new Button
            {
                Text = "Actualiser",
                Dock = DockStyle.Right,
                Width = 120,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(15, 118, 110),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _refreshButton.FlatAppearance.BorderSize = 0;
            _refreshButton.Click += async (sender, e) => await LoadDataAsync();
            toolbar.Controls.Add(_refreshButton);
            Controls.Add(toolbar);
            toolbar.BringToFront();

            FormClosed += (sender, e) =>
            {
                if (_loadCancellation != null)
                {
                    _loadCancellation.Cancel();
                }
            };
            Shown += async (sender, e) => await LoadDataAsync();
        }

        private static TabPage CreatePage(string title)
        {
            return new TabPage(title)
            {
                BackColor = Color.White,
                Padding = new Padding(8)
            };
        }

        private static Label AddSummaryCard(FlowLayoutPanel container, string title, string initialValue)
        {
            Panel card = new Panel
            {
                Width = 250,
                Height = 104,
                Margin = new Padding(8),
                Padding = new Padding(14),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            Label titleLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 28,
                Text = title,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Segoe UI", 8F, FontStyle.Bold)
            };
            Label valueLabel = new Label
            {
                Dock = DockStyle.Fill,
                Text = initialValue,
                ForeColor = Color.FromArgb(15, 118, 110),
                Font = new Font("Segoe UI", 19F, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };
            card.Controls.Add(valueLabel);
            card.Controls.Add(titleLabel);
            container.Controls.Add(card);
            return valueLabel;
        }

        private static Chart CreateArrearsChart()
        {
            Chart chart = CreateChart("Dossiers avec / sans impayé");
            chart.Legends.Add(new Legend("Dossiers")
            {
                Docking = Docking.Bottom,
                Alignment = StringAlignment.Center
            });

            Series series = new Series("Dossiers")
            {
                ChartType = SeriesChartType.Doughnut,
                IsValueShownAsLabel = true,
                Label = "#VALX: #VALY"
            };
            series.Points.AddXY("Avec impayé", 0);
            series.Points.AddXY("Sans impayé", 0);
            series.Points[0].Color = Color.FromArgb(15, 118, 110);
            series.Points[1].Color = Color.FromArgb(203, 213, 225);
            chart.Series.Add(series);
            chart.ChartAreas[0].Area3DStyle.Enable3D = false;
            return chart;
        }

        private static Chart CreateFinancialChart()
        {
            Chart chart = CreateChart("Cumuls enregistrés par champ");
            ChartArea area = chart.ChartAreas[0];
            area.AxisY.LabelStyle.Format = "N0";
            area.AxisY.IsStartedFromZero = true;
            area.AxisX.Interval = 1;
            area.AxisX.LabelStyle.Angle = -15;
            area.AxisX.MajorGrid.Enabled = false;
            area.AxisY.MajorGrid.LineColor = Color.FromArgb(226, 232, 240);

            Series series = new Series("Cumul")
            {
                ChartType = SeriesChartType.Column,
                IsValueShownAsLabel = true,
                LabelFormat = "N0",
                Color = Color.FromArgb(15, 118, 110)
            };
            series.Points.AddXY("Loyer", 0);
            series.Points.AddXY("Charges", 0);
            series.Points.AddXY("Taxes", 0);
            series.Points.AddXY("Total enregistré", 0);
            chart.Series.Add(series);
            return chart;
        }

        private static Chart CreateChart(string title)
        {
            Chart chart = new Chart
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Padding = new Padding(8)
            };
            ChartArea area = new ChartArea("Dashboard")
            {
                BackColor = Color.White
            };
            area.AxisX.LineColor = Color.FromArgb(203, 213, 225);
            area.AxisY.LineColor = Color.FromArgb(203, 213, 225);
            area.AxisX.LabelStyle.ForeColor = Color.FromArgb(71, 85, 105);
            area.AxisY.LabelStyle.ForeColor = Color.FromArgb(71, 85, 105);
            chart.ChartAreas.Add(area);
            chart.Titles.Add(new Title(title)
            {
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                ForeColor = Color.FromArgb(39, 52, 67)
            });
            return chart;
        }

        private static ComboBox CreateGeranceFilter()
        {
            return new ComboBox
            {
                Dock = DockStyle.Right,
                Width = 300,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(39, 52, 67)
            };
        }

        private static Panel CreateGeranceFilterBar(ComboBox geranceFilter)
        {
            Panel bar = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(8),
                BackColor = Color.White
            };
            Label label = new Label
            {
                Dock = DockStyle.Left,
                Width = 220,
                Text = "Filtrer par gérance",
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Color.FromArgb(15, 118, 110),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            bar.Controls.Add(geranceFilter);
            bar.Controls.Add(label);
            return bar;
        }

        private static DataGridView CreateGrid()
        {
            return new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AutoGenerateColumns = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = Color.FromArgb(226, 232, 240),
                EnableHeadersVisualStyles = false,
                ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = Color.FromArgb(15, 118, 110),
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9F, FontStyle.Bold)
                },
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = Color.White,
                    ForeColor = Color.FromArgb(39, 52, 67),
                    SelectionBackColor = Color.FromArgb(204, 235, 231),
                    SelectionForeColor = Color.FromArgb(39, 52, 67)
                },
                AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = Color.FromArgb(245, 248, 250)
                },
                RowTemplate = { Height = 30 },
                ColumnHeadersHeight = 36
            };
        }

        private static TextBox CreateSearchBox(string placeholder)
        {
            return new TextBox
            {
                Dock = DockStyle.Right,
                Width = 330,
                Margin = new Padding(4),
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 9F),
                BackColor = Color.White,
                ForeColor = Color.FromArgb(39, 52, 67),
                Tag = placeholder
            };
        }

        private static Control CreateSearchBar(TextBox searchBox, string title)
        {
            Panel bar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 48,
                Padding = new Padding(8),
                BackColor = Color.White
            };
            Label label = new Label
            {
                Dock = DockStyle.Left,
                Width = 300,
                Text = title,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Color.FromArgb(15, 118, 110),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            searchBox.Text = Convert.ToString(searchBox.Tag, CultureInfo.CurrentCulture);
            searchBox.ForeColor = Color.FromArgb(100, 116, 139);
            searchBox.Enter += (sender, e) =>
            {
                if (searchBox.Text == Convert.ToString(searchBox.Tag, CultureInfo.CurrentCulture))
                {
                    searchBox.Clear();
                    searchBox.ForeColor = Color.FromArgb(39, 52, 67);
                }
            };
            searchBox.Leave += (sender, e) =>
            {
                if (string.IsNullOrWhiteSpace(searchBox.Text))
                {
                    searchBox.Text = Convert.ToString(searchBox.Tag, CultureInfo.CurrentCulture);
                    searchBox.ForeColor = Color.FromArgb(100, 116, 139);
                }
            };
            bar.Controls.Add(searchBox);
            bar.Controls.Add(label);
            return bar;
        }

        private async Task LoadDataAsync()
        {
            if (_isLoading || IsDisposed)
            {
                return;
            }

            _isLoading = true;
            _refreshButton.Enabled = false;
            _statusLabel.Text = "Chargement des données...";
            CancellationTokenSource loadCancellation = new CancellationTokenSource();
            _loadCancellation = loadCancellation;
            CancellationToken cancellationToken = loadCancellation.Token;
            Stopwatch loadTimer = Stopwatch.StartNew();
            string connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + AGI_DB.PathDataBase.Trim() + ";";
            string query = "SELECT [code loc] AS [Code], [CODE GER] AS [Gérance], [nom loc] AS [Locataire], " +
                "[adresse] AS [Adresse], [datloc] AS [Date d'entrée], [Loyer] AS [Loyer], [CHARGE] AS [Charges], " +
                "[TAXE] AS [Taxes], [total] AS [Total enregistré], [impy] AS [Valeur impayée] " +
                "FROM [loc] WHERE [code loc] IS NOT NULL ORDER BY [nom loc]";
            try
            {
                DataTable loadedTenants = await Task.Run(() =>
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    DataTable tenants = new DataTable();
                    using (OleDbConnection connection = new OleDbConnection(connectionString))
                    using (OleDbCommand command = new OleDbCommand(query, connection))
                    using (CancellationTokenRegistration registration = cancellationToken.Register(() => command.Cancel()))
                    using (OleDbDataAdapter adapter = new OleDbDataAdapter(command))
                    {
                        adapter.Fill(tenants);
                    }
                    cancellationToken.ThrowIfCancellationRequested();
                    return tenants;
                }, cancellationToken);

                long databaseLoadMilliseconds = loadTimer.ElapsedMilliseconds;
                if (cancellationToken.IsCancellationRequested || IsDisposed)
                {
                    return;
                }

                Stopwatch bindTimer = Stopwatch.StartNew();
                _tenants = loadedTenants;
                _arrears = CreateArrearsTable(_tenants);
                BindGeranceFilter(_tenants);
                UpdateOverview();
                _allTenantsGrid.DataSource = _tenants.DefaultView;
                _arrearsGrid.DataSource = _arrears.DefaultView;
                _statusLabel.Text = "Données actualisées le " + DateTime.Now.ToString("dd/MM/yyyy à HH:mm", CultureInfo.CurrentCulture) +
                    ". Le suivi des impayés repose sur la valeur enregistrée dans loc.impy ; elle est affichée telle quelle et n'est pas assimilée à un montant.";
                ApplyTenantFilter();
                ApplyArrearsFilter();
                SetDetails(null);
                bindTimer.Stop();
                Debug.WriteLine("[Perf] FormPilotage dataLoadMs=" + databaseLoadMilliseconds +
                    ", bindAndProcessingMs=" + bindTimer.ElapsedMilliseconds +
                    ", rows=" + _tenants.Rows.Count +
                    ", totalMs=" + loadTimer.ElapsedMilliseconds);
            }
            catch (Exception ex)
            {
                if (!cancellationToken.IsCancellationRequested && !IsDisposed)
                {
                    _statusLabel.Text = "Erreur de chargement des données.";
                    MessageBox.Show("Impossible de charger le tableau de bord immobilier : " + ex.Message,
                        "Erreur de chargement", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            finally
            {
                if (ReferenceEquals(_loadCancellation, loadCancellation))
                {
                    _loadCancellation = null;
                }
                loadCancellation.Dispose();
                _isLoading = false;
                if (!IsDisposed)
                {
                    _refreshButton.Enabled = true;
                }
            }
        }

        private void BindGeranceFilter(DataTable tenants)
        {
            string previousGerance = GetSelectedGeranceCode();
            DataTable options = new DataTable();
            options.Columns.Add("Code", typeof(string));
            options.Columns.Add("Libelle", typeof(string));
            options.Rows.Add(string.Empty, "Toutes les gérances");

            DataTable gerances = tenants.DefaultView.ToTable(true, "Gérance");
            foreach (DataRow gerance in gerances.Rows)
            {
                string code = Convert.ToString(gerance["Gérance"], CultureInfo.CurrentCulture).Trim();
                if (!string.IsNullOrEmpty(code))
                {
                    options.Rows.Add(code, code);
                }
            }

            _isBindingGeranceFilter = true;
            try
            {
                _geranceFilter.DataSource = null;
                _geranceFilter.DisplayMember = "Libelle";
                _geranceFilter.ValueMember = "Code";
                _geranceFilter.DataSource = options;
                if (string.IsNullOrEmpty(previousGerance))
                {
                    _geranceFilter.SelectedIndex = 0;
                }
                else
                {
                    _geranceFilter.SelectedValue = previousGerance;
                    if (_geranceFilter.SelectedIndex < 0)
                    {
                        _geranceFilter.SelectedIndex = 0;
                    }
                }
            }
            finally
            {
                _isBindingGeranceFilter = false;
            }
        }

        private string GetSelectedGeranceCode()
        {
            object selectedValue = _geranceFilter.SelectedValue;
            if (selectedValue == null || selectedValue == DBNull.Value)
            {
                return string.Empty;
            }

            return Convert.ToString(selectedValue, CultureInfo.CurrentCulture).Trim();
        }

        private void UpdateOverview()
        {
            if (_tenants == null)
            {
                return;
            }

            DataTable filteredTenants = FilterTenantsByGerance(_tenants, GetSelectedGeranceCode());
            DataTable filteredArrears = CreateArrearsTable(filteredTenants);
            UpdateCharts(filteredTenants, filteredArrears.Rows.Count);
            _tenantCountValue.Text = filteredTenants.Rows.Count.ToString("N0", CultureInfo.CurrentCulture);
            _arrearsCountValue.Text = filteredArrears.Rows.Count.ToString("N0", CultureInfo.CurrentCulture);
            _totalValue.Text = CalculateRegisteredTotal(filteredTenants).ToString("N2", CultureInfo.CurrentCulture);
        }

        private void UpdateCharts(DataTable tenants, int arrearsCount)
        {
            Series arrearsSeries = _arrearsChart.Series[0];
            arrearsSeries.Points[0].SetValueY(arrearsCount);
            arrearsSeries.Points[1].SetValueY(Math.Max(0, tenants.Rows.Count - arrearsCount));

            Series financialSeries = _financialChart.Series[0];
            financialSeries.Points[0].SetValueY(SumColumn(tenants, "Loyer"));
            financialSeries.Points[1].SetValueY(SumColumn(tenants, "Charges"));
            financialSeries.Points[2].SetValueY(SumColumn(tenants, "Taxes"));
            financialSeries.Points[3].SetValueY(SumColumn(tenants, "Total enregistré"));
            _arrearsChart.Refresh();
            _financialChart.Refresh();
        }

        private static double SumColumn(DataTable table, string columnName)
        {
            double sum = 0;
            foreach (DataRow row in table.Rows)
            {
                if (row[columnName] == DBNull.Value)
                {
                    continue;
                }

                string text = Convert.ToString(row[columnName], CultureInfo.CurrentCulture);
                decimal value;
                if (decimal.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out value) ||
                    decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out value))
                {
                    sum += (double)value;
                }
            }
            return sum;
        }

        private static DataTable CreateArrearsTable(DataTable tenants)
        {
            DataTable arrears = tenants.Clone();
            foreach (DataRow tenant in tenants.Rows)
            {
                if (HasArrears(tenant["Valeur impayée"]))
                {
                    arrears.ImportRow(tenant);
                }
            }
            return arrears;
        }

        private static DataTable FilterTenantsByGerance(DataTable tenants, string geranceCode)
        {
            if (string.IsNullOrWhiteSpace(geranceCode))
            {
                return tenants;
            }

            DataTable filtered = tenants.Clone();
            foreach (DataRow tenant in tenants.Rows)
            {
                object tenantGerance = tenant["Gérance"];
                if (tenantGerance != DBNull.Value &&
                    string.Equals(Convert.ToString(tenantGerance, CultureInfo.CurrentCulture).Trim(), geranceCode,
                        StringComparison.CurrentCultureIgnoreCase))
                {
                    filtered.ImportRow(tenant);
                }
            }

            return filtered;
        }

        private static bool HasArrears(object value)
        {
            if (value == null || value == DBNull.Value)
            {
                return false;
            }

            string text = Convert.ToString(value, CultureInfo.CurrentCulture).Trim();
            if (text.Length == 0)
            {
                return false;
            }

            decimal amount;
            if (decimal.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out amount) ||
                decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out amount))
            {
                return amount != 0;
            }

            string normalized = text.Replace(" ", "").Replace("0", "").Replace("/", "").Replace("-", "").Replace(",", "").Replace(".", "");
            return normalized.Length > 0;
        }

        private static decimal CalculateRegisteredTotal(DataTable tenants)
        {
            decimal total = 0;
            foreach (DataRow row in tenants.Rows)
            {
                if (row["Total enregistré"] == DBNull.Value)
                {
                    continue;
                }

                decimal value;
                string text = Convert.ToString(row["Total enregistré"], CultureInfo.CurrentCulture);
                if (decimal.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out value) ||
                    decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out value))
                {
                    total += value;
                }
            }
            return total;
        }

        private void ApplyTenantFilter()
        {
            if (_tenants == null)
            {
                return;
            }

            string search = GetSearchText(_tenantSearch);
            _allTenantsGrid.DataSource = CreateFilteredView(_tenants, search);
        }

        private void ApplyArrearsFilter()
        {
            if (_arrears == null)
            {
                return;
            }

            string search = GetSearchText(_arrearsSearch);
            _arrearsGrid.DataSource = CreateFilteredView(_arrears, search);
        }

        private static string GetSearchText(TextBox searchBox)
        {
            string text = searchBox.Text;
            if (text == Convert.ToString(searchBox.Tag, CultureInfo.CurrentCulture))
            {
                return string.Empty;
            }
            return text.Trim();
        }

        private static DataView CreateFilteredView(DataTable source, string search)
        {
            DataTable filtered = source.Clone();
            foreach (DataRow row in source.Rows)
            {
                bool matches = string.IsNullOrEmpty(search);
                if (!matches)
                {
                    foreach (object value in row.ItemArray)
                    {
                        if (value != DBNull.Value && Convert.ToString(value, CultureInfo.CurrentCulture)
                            .IndexOf(search, StringComparison.CurrentCultureIgnoreCase) >= 0)
                        {
                            matches = true;
                            break;
                        }
                    }
                }

                if (matches)
                {
                    filtered.ImportRow(row);
                }
            }
            return filtered.DefaultView;
        }

        private void TenantSelectionChanged(object sender, EventArgs e)
        {
            DataGridView grid = sender as DataGridView;
            if (grid == null || grid.CurrentRow == null)
            {
                SetDetails(null);
                return;
            }

            DataRowView rowView = grid.CurrentRow.DataBoundItem as DataRowView;
            if (rowView == null)
            {
                SetDetails(null);
                return;
            }

            SetDetails(rowView.Row);
        }

        private void SetDetails(DataRow row)
        {
            _detailsLayout.SuspendLayout();
            _detailsLayout.Controls.Clear();
            _detailsLayout.RowStyles.Clear();
            _detailsLayout.RowCount = 0;

            string[] fields = { "Code", "Gérance", "Locataire", "Adresse", "Date d'entrée", "Loyer", "Charges", "Taxes", "Total enregistré", "Valeur impayée" };
            foreach (string field in fields)
            {
                string value = row == null || row[field] == DBNull.Value
                    ? "Sélectionnez un dossier dans l'onglet Locataires ou Suivi des impayés."
                    : Convert.ToString(row[field], CultureInfo.CurrentCulture);
                AddDetailRow(field, value);
            }

            _detailsLayout.ResumeLayout(true);
        }

        private void AddDetailRow(string title, string value)
        {
            int rowIndex = _detailsLayout.RowCount++;
            _detailsLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label titleLabel = new Label
            {
                Text = title,
                AutoSize = true,
                Padding = new Padding(4, 8, 8, 8),
                ForeColor = Color.FromArgb(71, 85, 105),
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            Label valueLabel = new Label
            {
                Text = value,
                AutoSize = true,
                MaximumSize = new Size(700, 0),
                Padding = new Padding(4, 8, 8, 8),
                ForeColor = Color.FromArgb(39, 52, 67)
            };
            _detailsLayout.Controls.Add(titleLabel, 0, rowIndex);
            _detailsLayout.Controls.Add(valueLabel, 1, rowIndex);
        }
    }
}
