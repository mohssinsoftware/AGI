using System;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PKNK_CNPM.Forms
{
    public partial class FormArrTrimestere : Form
    {
        public FormArrTrimestere()
        {
            InitializeComponent();
            this.Icon = new Icon("AGI.ico");
            ConfigureTrimesterActions();
        }

        private void ConfigureTrimesterActions()
        {
            Label description = new Label
            {
                Dock = DockStyle.Fill,
                Text = "Arrêtez le trimestre en cours ou choisissez une période archivée à réactiver.",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.FromArgb(71, 85, 105),
                Font = new Font("Segoe UI", 11F, FontStyle.Regular)
            };

            TableLayoutPanel buttonsLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.White
            };
            buttonsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            buttonsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            StyleTrimesterButton(RunQuery, "Arrêter le trimestre");
            StyleTrimesterButton(btnThemKH, "Voir / réactiver les trimestres");
            buttonsLayout.Controls.Add(RunQuery, 0, 0);
            buttonsLayout.Controls.Add(btnThemKH, 1, 0);

            TableLayoutPanel contentLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(32),
                BackColor = Color.White
            };
            contentLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            contentLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            contentLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
            contentLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 112F));
            contentLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            contentLayout.Controls.Add(description, 0, 1);
            contentLayout.Controls.Add(buttonsLayout, 0, 2);

            LancerRequet.Controls.Clear();
            LancerRequet.Controls.Add(contentLayout);
        }

        private static void StyleTrimesterButton(Button button, string text)
        {
            button.Anchor = AnchorStyles.None;
            button.AutoSize = false;
            button.BackColor = Color.FromArgb(0, 150, 136);
            button.Cursor = Cursors.Hand;
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderSize = 0;
            button.FlatAppearance.MouseOverBackColor = Color.FromArgb(0, 130, 118);
            button.FlatAppearance.MouseDownBackColor = Color.FromArgb(0, 110, 100);
            button.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            button.ForeColor = Color.White;
            button.Image = null;
            button.Padding = new Padding(8);
            button.Size = new Size(380, 76);
            button.Text = text;
            button.TextAlign = ContentAlignment.MiddleCenter;
            button.UseVisualStyleBackColor = false;
        }

        /****************************************************************************************************/

        private void FormArrTrimestere_Load(object sender, EventArgs e)
        {
            LoadTheme();
            setCount();
        }
        private void LoadTheme()
        {
            foreach (Control btns in this.Controls)
            {
                if (btns.GetType() == typeof(Button))
                {   
                    Button btn= (Button)btns;
                    btns.BackColor = Themecolor.PrimaryColor;
                    btns.ForeColor = Color.White;
                    btn.FlatAppearance.BorderColor = Themecolor.SecondaryColor;
                    
                }
            }
        }

        private void setCount()
        {
         //   txtTong.Text = khachHangService.GetAll().Count.ToString();
        }

        private void clearValue()
        {
        }




        private void btnSua_Click(object sender, EventArgs e)
        {
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
        }


        private void btnKhamLamSan_Click(object sender, EventArgs e)
        {

        }

        private void btnCanLamSan_Click(object sender, EventArgs e)
        {

        }


        private void panel7_Paint(object sender, PaintEventArgs e)
        {

        }

        private void MAJCodeLocatire_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void btnHistoriqueTrimester_Click(object sender, EventArgs e)
        {
            using (FormHistoriqueTrimester historique = new FormHistoriqueTrimester())
            {
                historique.ShowDialog();
            }
        }

        private void RunQuery_Click(object sender, EventArgs e)
        {
            DialogResult confirmation = MessageBox.Show(
                "La base active sera sauvegardée, puis les encaissements du trimestre seront archivés et retirés de l'ERP. " +
                "Le cumul payé (loc.py) sera remis à zéro pour commencer un nouveau trimestre. Continuer ?",
                "Arrêter le trimestre",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            if (confirmation != DialogResult.Yes)
            {
                return;
            }

            string archivePath = null;
            try
            {
                string databasePath = AGI_DB.PathDataBase.Trim();
                archivePath = TrimesterArchiveManager.CreateArchiveCopy(databasePath, "Arrete");
                string connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + databasePath + ";";

                using (OleDbConnection connection = new OleDbConnection(connectionString))
                {
                    connection.Open();
                    using (OleDbTransaction transaction = connection.BeginTransaction())
                    {
                        try
                        {
                            ExecuteNonQuery(connection, transaction, "DELETE FROM [loc_encs]");
                            ExecuteNonQuery(connection, transaction, "DELETE FROM [Encaissement]");
                            ExecuteNonQuery(connection, transaction, "UPDATE [loc] SET [py] = 0");
                            ExecuteNonQuery(connection, transaction,
                                "INSERT INTO [Historique_Trimester] ([Intitule], [date]) VALUES (?, ?)",
                                Path.GetFileName(archivePath), DateTime.Now);
                            transaction.Commit();
                        }
                        catch
                        {
                            transaction.Rollback();
                            throw;
                        }
                    }
                }

                MessageBox.Show(
                    "Le trimestre est arrêté et le nouveau trimestre est prêt.\r\n\r\nArchive : " + archivePath,
                    "Nouveau trimestre", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                string archiveMessage = string.IsNullOrEmpty(archivePath)
                    ? string.Empty
                    : "\r\n\r\nLa copie de sauvegarde a été conservée ici : " + archivePath;
                MessageBox.Show(
                    "Impossible de terminer l'arrêt du trimestre. Vérifiez l'état de la base avant de réessayer.\r\n\r\n" +
                    ex.Message + archiveMessage,
                    "Erreur d'arrêt du trimestre", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static void ExecuteNonQuery(OleDbConnection connection, OleDbTransaction transaction,
            string query, params object[] parameters)
        {
            using (OleDbCommand command = new OleDbCommand(query, connection, transaction))
            {
                foreach (object parameter in parameters)
                {
                    command.Parameters.AddWithValue("?", parameter);
                }
                command.ExecuteNonQuery();
            }
        }
    }
}
