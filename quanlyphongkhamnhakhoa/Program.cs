using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PKNK_CNPM
{
    public static class AGI_DB
    {
        private static readonly string PathConfiguration = Path.GetFullPath("FilePathDataBase.txt");

        public static string PathDataBase = File.ReadAllText(PathConfiguration).Trim();

        public static void SetPathDataBase(string path)
        {
            string fullPath = Path.GetFullPath(path.Trim());
            string temporaryPath = PathConfiguration + ".tmp";

            try
            {
                File.WriteAllText(temporaryPath, fullPath);
                if (File.Exists(PathConfiguration))
                {
                    File.Replace(temporaryPath, PathConfiguration, null);
                }
                else
                {
                    File.Move(temporaryPath, PathConfiguration);
                }

                PathDataBase = fullPath;
            }
            finally
            {
                if (File.Exists(temporaryPath))
                {
                    File.Delete(temporaryPath);
                }
            }
        }
    }

    internal static class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                AssemblyName requestedName = new AssemblyName(args.Name);
                if (!string.Equals(requestedName.Name, "BouncyCastle.Cryptography", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                byte[] assemblyBytes = Properties.Resources.bouncyCastle;
                if (assemblyBytes == null || assemblyBytes.Length == 0)
                {
                    throw new FileNotFoundException("La dépendance BouncyCastle requise par iTextSharp est introuvable.");
                }

                return Assembly.Load(assemblyBytes);
            };

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            //Application.Run(new frmLoginPage());frmHomeScreen

            Application.Run(new frmHomeScreen());
        }
    }
}
