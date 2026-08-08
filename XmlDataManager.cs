using System;
using System.IO;

namespace import_excel
{
    /// <summary>
    /// Classe statique pour gérer le partage des données XML entre Form1 et Form2
    /// </summary>
    public static class XmlDataManager
    {
        private static string _xmlContent = string.Empty;
        private static string _xmlFilePath = string.Empty;
        private static DateTime _lastModified = DateTime.MinValue;

        /// <summary>
        /// Propriété pour obtenir le contenu XML actuel
        /// </summary>
        public static string XmlContent
        {
            get { return _xmlContent; }
        }

        /// <summary>
        /// Propriété pour obtenir le chemin du fichier XML actuel
        /// </summary>
        public static string XmlFilePath
        {
            get { return _xmlFilePath; }
        }

        /// <summary>
        /// Propriété pour obtenir la date de dernière modification
        /// </summary>
        public static DateTime LastModified
        {
            get { return _lastModified; }
        }

        /// <summary>
        /// Indique si un fichier XML est actuellement chargé
        /// </summary>
        public static bool HasXmlData
        {
            get { return !string.IsNullOrEmpty(_xmlContent); }
        }

        /// <summary>
        /// Met à jour le contenu XML avec un nouveau fichier
        /// </summary>
        /// <param name="filePath">Chemin du fichier XML</param>
        /// <param name="xmlContent">Contenu du fichier XML</param>
        public static void UpdateXmlData(string filePath, string xmlContent)
        {
            _xmlFilePath = filePath;
            _xmlContent = xmlContent;
            _lastModified = DateTime.Now;

            // Log pour le débogage
            System.Diagnostics.Debug.WriteLine($"=== XML DATA UPDATED ===");
            System.Diagnostics.Debug.WriteLine($"File: {filePath}");
            System.Diagnostics.Debug.WriteLine($"Content Length: {xmlContent?.Length ?? 0}");
            System.Diagnostics.Debug.WriteLine($"Last Modified: {_lastModified}");
        }

        /// <summary>
        /// Met à jour le contenu XML avec un nouveau contenu (sans fichier)
        /// </summary>
        /// <param name="xmlContent">Nouveau contenu XML</param>
        public static void UpdateXmlContent(string xmlContent)
        {
            _xmlContent = xmlContent;
            _lastModified = DateTime.Now;

            // Log pour le débogage
            System.Diagnostics.Debug.WriteLine($"=== XML CONTENT UPDATED ===");
            System.Diagnostics.Debug.WriteLine($"Content Length: {xmlContent?.Length ?? 0}");
            System.Diagnostics.Debug.WriteLine($"Last Modified: {_lastModified}");
        }

        /// <summary>
        /// Efface les données XML stockées
        /// </summary>
        public static void ClearXmlData()
        {
            _xmlContent = string.Empty;
            _xmlFilePath = string.Empty;
            _lastModified = DateTime.MinValue;

            System.Diagnostics.Debug.WriteLine("=== XML DATA CLEARED ===");
        }

        /// <summary>
        /// Vérifie si le fichier XML a été modifié depuis la dernière fois
        /// </summary>
        /// <returns>True si le fichier a été modifié</returns>
        public static bool IsFileModified()
        {
            if (string.IsNullOrEmpty(_xmlFilePath) || !File.Exists(_xmlFilePath))
                return false;

            try
            {
                DateTime fileLastWrite = File.GetLastWriteTime(_xmlFilePath);
                return fileLastWrite > _lastModified;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Recharge le fichier XML depuis le disque si il a été modifié
        /// </summary>
        /// <returns>True si le fichier a été rechargé</returns>
        public static bool ReloadIfModified()
        {
            if (IsFileModified())
            {
                try
                {
                    string newContent = File.ReadAllText(_xmlFilePath);
                    UpdateXmlContent(newContent);
                    return true;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Erreur lors du rechargement du fichier XML: {ex.Message}"
                    );
                    return false;
                }
            }
            return false;
        }
    }
}
