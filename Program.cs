using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using DevExpress.LookAndFeel;
using DevExpress.Skins;
using DevExpress.UserSkins;
using Newtonsoft.Json;

namespace import_excel
{
    public class AppConfig
    {
        public string DatabaseName { get; set; }
        public string ServerName { get; set; }
        public string PathXml { get; set; }
        public string MySqlUsername { get; set; }
        public string MySqlPassword { get; set; }
    }

    static class Program
    {
        private static AppConfig _config;

        /// <summary>
        /// Gets the application configuration.
        /// </summary>
        public static AppConfig Config
        {
            get
            {
                if (_config == null)
                {
                    LoadConfiguration();
                }
                return _config;
            }
        }

        /// <summary>
        /// Loads the configuration from config.json file.
        /// </summary>
        private static void LoadConfiguration()
        {
            var configPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "config.json");

            try
            {
                var configJson = File.ReadAllText(configPath);
                _config = JsonConvert.DeserializeObject<AppConfig>(configJson);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Error loading configuration file: {ex.Message}",
                    "Configuration Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                // Set default values if loading fails
                _config = new AppConfig
                {
                    DatabaseName = "mdt_test",
                    ServerName = "localhost",
                    MySqlUsername = "root",
                    MySqlPassword = "1261986",
                };
            }
        }

        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // Load configuration from JSON file
            var config = Config;

            // Configure AtooERP connection string
            /*try
            {
                Properties.Settings.Default["atooerpConnectionString"] = AtooERP
                    .Network_setting.getConnectionString()
                    .Replace("database=atooerp", $"database={config.DatabaseName}")
                    .Replace("server=localhost", $"server={config.ServerName}")
                    .Replace(
                        ";Connect Timeout=300;connectionlifetime=0;defaultcommandtimeout=300",
                        string.Empty
                    )
                    .Replace(
                        ";connectiontimeout=20000;connectionlifetime=20000;defaultcommandtimeout=20000;persistsecurityinfo=True",
                        string.Empty
                    );

                AtooERP.Network_setting.setConnectionString(
                    Properties.Settings.Default["atooerpConnectionString"].ToString()
                );
                AtooERP.Network_setting.getConnectionString();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Error configuring connection: {ex.Message}",
                    "Configuration Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return;
            } */

            Application.Run(new Form1());
        }
    }
}
