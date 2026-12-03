using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Rectangle = iTextSharp.text.Rectangle;

namespace PKNK_CNPM.Forms
{
    public partial class FormHistoriqueTrimester : Form
    {
        private DataTable _dataTableValideEncaissement;

        public FormHistoriqueTrimester()
        {
            InitializeComponent();
            this.Icon = new Icon("AGI.ico");
            LoadData_ValiderEncaissement();
        }

        private void LoadData_ValiderEncaissement()
        {
            try
            {
                _dataTableValideEncaissement = TrimesterArchiveManager.GetArchives(AGI_DB.PathDataBase);
                _dataTableValideEncaissement.DefaultView.Sort = "[Date Trimestere] DESC";
                dataGridViewHisTrimestre.DataSource = _dataTableValideEncaissement.DefaultView;
                dataGridViewHisTrimestre.Columns["Chemin archive"].Visible = false;
                btnThemKH.Enabled = _dataTableValideEncaissement.Rows.Count > 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Impossible de charger les trimestres archivés : " + ex.Message,
                    "Erreur de chargement", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }




        /*-- UPDATE DATETIME VALUE ----------------------------------------------------------------*/
        /*-- UPDATE DATETIME VALUE ----------------------------------------------------------------*/


        private void MAJCodeGerance_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        /****************************************************************************************************/

        private void FormHistoriqueTrimester_Load(object sender, EventArgs e)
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
            LoadData_ValiderEncaissement();
        }

        private void btnReactiverTrimestre_Click(object sender, EventArgs e)
        {
            DataGridViewRow selectedRow = dataGridViewHisTrimestre.SelectedRows.Count > 0
                ? dataGridViewHisTrimestre.SelectedRows[0]
                : dataGridViewHisTrimestre.CurrentRow;
            if (selectedRow == null || selectedRow.Cells["Chemin archive"].Value == null)
            {
                MessageBox.Show("Sélectionnez un trimestre archivé à réactiver.",
                    "Aucun trimestre sélectionné", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string archivePath = Convert.ToString(selectedRow.Cells["Chemin archive"].Value, CultureInfo.CurrentCulture);
            string archiveTitle = Convert.ToString(selectedRow.Cells["Intitulé Trimestere"].Value, CultureInfo.CurrentCulture);
            if (!File.Exists(archivePath))
            {
                MessageBox.Show("Le fichier d'archive n'existe plus : " + archivePath,
                    "Archive introuvable", MessageBoxButtons.OK, MessageBoxIcon.Error);
                LoadData_ValiderEncaissement();
                return;
            }

            DialogResult confirmation = MessageBox.Show(
                "Le trimestre courant sera sauvegardé. « " + archiveTitle + " » deviendra ensuite le trimestre actif de l'ERP. " +
                "Une copie de travail sera créée pour préserver l'archive d'origine, puis l'application redémarrera. Continuer ?",
                "Réactiver un trimestre", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (confirmation != DialogResult.Yes)
            {
                return;
            }

            string currentBackupPath = null;
            try
            {
                string currentDatabasePath = AGI_DB.PathDataBase.Trim();
                if (string.Equals(Path.GetFullPath(currentDatabasePath), Path.GetFullPath(archivePath),
                    StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Ce trimestre est déjà actif dans l'ERP.",
                        "Trimestre déjà actif", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                currentBackupPath = TrimesterArchiveManager.CreateArchiveCopy(
                    currentDatabasePath, "SauvegardeAvantRetour");
                string workingCopyPath = TrimesterArchiveManager.CreateWorkingCopy(
                    archivePath, currentDatabasePath);
                AGI_DB.SetPathDataBase(workingCopyPath);
            }
            catch (Exception ex)
            {
                string backupMessage = string.IsNullOrEmpty(currentBackupPath)
                    ? string.Empty
                    : "\r\n\r\nLe trimestre courant a été sauvegardé ici : " + currentBackupPath;
                MessageBox.Show(
                    "Impossible de réactiver ce trimestre. La base active n'a pas été changée.\r\n\r\n" +
                    ex.Message + backupMessage,
                    "Erreur de réactivation", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            MessageBox.Show(
                "Le trimestre « " + archiveTitle + " » est maintenant actif. Le trimestre précédent a été sauvegardé sous " +
                Path.GetFileName(currentBackupPath) + ". L'ERP va redémarrer pour ouvrir la nouvelle base.",
                "Trimestre réactivé", MessageBoxButtons.OK, MessageBoxIcon.Information);
            Application.Restart();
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
        

        private void btnRechercheParCodeGerance_Click(object sender, EventArgs e)
        {
            if (_dataTableValideEncaissement == null)
            {
                return;
            }

            string search = txtRechercheCodeTrimestere.Text.Trim().Replace("'", "''");
            DataView view = _dataTableValideEncaissement.DefaultView;
            view.RowFilter = string.IsNullOrEmpty(search)
                ? string.Empty
                : "[Code Trimestere] LIKE '%" + search + "%'";
            dataGridViewHisTrimestre.DataSource = view;
        }

        private void textDateLoyer_ValueChanged(object sender, EventArgs e)
        {
            if (_dataTableValideEncaissement == null)
            {
                return;
            }

            DateTime selectedDate = textDateTrimestre.Value.Date;
            DataView view = _dataTableValideEncaissement.DefaultView;
            view.RowFilter = string.Format(CultureInfo.InvariantCulture,
                "[Date Trimestere] >= #{0:MM/dd/yyyy}# AND [Date Trimestere] < #{1:MM/dd/yyyy}#",
                selectedDate, selectedDate.AddDays(1));
            dataGridViewHisTrimestre.DataSource = view;
        }
    }

    public static class TrimesterArchiveManager
    {
        private const string ArchiveDirectoryName = "Trimestere";

        public static string GetArchiveDirectory(string databasePath)
        {
            string fullDatabasePath = Path.GetFullPath(databasePath.Trim());
            string databaseDirectory = Path.GetDirectoryName(fullDatabasePath);
            if (string.Equals(Path.GetFileName(databaseDirectory), ArchiveDirectoryName,
                StringComparison.OrdinalIgnoreCase))
            {
                return databaseDirectory;
            }

            return Path.Combine(databaseDirectory, ArchiveDirectoryName);
        }

        public static string CreateArchiveCopy(string databasePath, string archiveType)
        {
            string sourcePath = Path.GetFullPath(databasePath.Trim());
            if (!File.Exists(sourcePath))
            {
                throw new FileNotFoundException("La base de données active est introuvable.", sourcePath);
            }

            string archiveDirectory = GetArchiveDirectory(sourcePath);
            Directory.CreateDirectory(archiveDirectory);
            string archivePath = GetUniqueDatabasePath(archiveDirectory, "Trimestre_" + archiveType);
            File.Copy(sourcePath, archivePath, false);
            return archivePath;
        }

        public static string CreateWorkingCopy(string archivePath, string activeDatabasePath)
        {
            string sourcePath = Path.GetFullPath(archivePath.Trim());
            if (!File.Exists(sourcePath))
            {
                throw new FileNotFoundException("L'archive sélectionnée est introuvable.", sourcePath);
            }

            string workingDirectory = GetArchiveDirectory(activeDatabasePath);
            Directory.CreateDirectory(workingDirectory);
            string workingPath = GetUniqueDatabasePath(workingDirectory, "Trimestre_Actif");
            File.Copy(sourcePath, workingPath, false);
            return workingPath;
        }

        public static DataTable GetArchives(string activeDatabasePath)
        {
            DataTable archives = new DataTable();
            archives.Columns.Add("Code Trimestere", typeof(string));
            archives.Columns.Add("Intitulé Trimestere", typeof(string));
            archives.Columns.Add("Date Trimestere", typeof(DateTime));
            archives.Columns.Add("Chemin archive", typeof(string));

            string activePath = Path.GetFullPath(activeDatabasePath.Trim());
            HashSet<string> directories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> archivePaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            AddArchiveDirectory(directories, GetArchiveDirectory(activePath));
            AddArchiveDirectory(directories, Path.Combine(AppDomain.CurrentDomain.BaseDirectory, ArchiveDirectoryName));
            AddArchiveDirectory(directories, Path.Combine(Environment.CurrentDirectory, ArchiveDirectoryName));

            foreach (string directory in directories)
            {
                if (!Directory.Exists(directory))
                {
                    continue;
                }

                foreach (string filePath in Directory.GetFiles(directory, "*.mdb", SearchOption.TopDirectoryOnly))
                {
                    string fullPath = Path.GetFullPath(filePath);
                    string fileName = Path.GetFileNameWithoutExtension(fullPath);
                    if (string.Equals(fullPath, activePath, StringComparison.OrdinalIgnoreCase) ||
                        fileName.StartsWith("Trimestre_Actif_", StringComparison.OrdinalIgnoreCase) ||
                        !archivePaths.Add(fullPath))
                    {
                        continue;
                    }

                    DateTime archiveDate = GetArchiveDate(fullPath);
                    DataRow row = archives.NewRow();
                    row["Code Trimestere"] = fileName;
                    row["Intitulé Trimestere"] = GetArchiveTitle(fileName, archiveDate);
                    row["Date Trimestere"] = archiveDate;
                    row["Chemin archive"] = fullPath;
                    archives.Rows.Add(row);
                }
            }

            return archives;
        }

        private static void AddArchiveDirectory(HashSet<string> directories, string directory)
        {
            directories.Add(Path.GetFullPath(directory));
        }

        private static string GetUniqueDatabasePath(string directory, string prefix)
        {
            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmssfff", CultureInfo.InvariantCulture);
            string fileName = prefix + "_" + timestamp + ".mdb";
            string path = Path.Combine(directory, fileName);
            int suffix = 1;
            while (File.Exists(path))
            {
                path = Path.Combine(directory, prefix + "_" + timestamp + "_" + suffix.ToString(CultureInfo.InvariantCulture) + ".mdb");
                suffix++;
            }

            return path;
        }

        private static DateTime GetArchiveDate(string path)
        {
            string fileName = Path.GetFileNameWithoutExtension(path);
            string[] prefixes = { "Trimestre_Arrete_", "Trimestre_SauvegardeAvantRetour_", "AGI_DB_" };
            string[] formats = { "yyyyMMdd_HHmmssfff", "yyyyMMdd_HHmmss", "yyyyMMdd" };

            foreach (string prefix in prefixes)
            {
                if (fileName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    string value = fileName.Substring(prefix.Length);
                    DateTime parsedDate;
                    if (DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out parsedDate))
                    {
                        return parsedDate;
                    }
                    break;
                }
            }

            return File.GetLastWriteTime(path);
        }

        private static string GetArchiveTitle(string fileName, DateTime archiveDate)
        {
            string title;
            if (fileName.StartsWith("Trimestre_Arrete_", StringComparison.OrdinalIgnoreCase) ||
                fileName.StartsWith("AGI_DB_", StringComparison.OrdinalIgnoreCase))
            {
                title = "Trimestre arrêté";
            }
            else if (fileName.StartsWith("Trimestre_SauvegardeAvantRetour_", StringComparison.OrdinalIgnoreCase))
            {
                title = "Sauvegarde du trimestre courant";
            }
            else
            {
                title = fileName;
            }

            if (title == fileName)
            {
                return title;
            }

            return title + " - " + archiveDate.ToString("dd/MM/yyyy HH:mm", CultureInfo.CurrentCulture);
        }
    }
}
