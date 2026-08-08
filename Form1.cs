using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;

namespace import_excel
{
    public partial class Form1 : AtooERP.deskTopModel.deskTopModelForm.deskTopModelFormState
    {
        public Form1()
        {
            this.titre.Text = "Choix modèle XML";
            InitializeComponent();
            this.textEdit1.Text = @"C:\\Users\\pc\\source\\repos\\import_excel";

            // Charger automatiquement les fichiers XML au démarrage (sans messages)
            LoadXmlFilesSilent();

            // Configurer la coloration de la ligne sélectionnée en jaune
            this.gridView1.RowStyle += gridView1_RowStyle;
            this.gridView1.FocusedRowChanged += gridView1_FocusedRowChanged;
            this.gridView1.RowClick += gridView1_RowClick;
            this.gridView1.Layout += gridView1_Layout;
            this.gridView1.DataSourceChanged += gridView1_DataSourceChanged;
            this.Shown += Form1_Shown;

            // Désactiver la couleur de sélection par défaut de DevExpress
            this.gridView1.OptionsSelection.EnableAppearanceFocusedCell = false;
            this.gridView1.Appearance.FocusedRow.BackColor = Color.Transparent;
            this.gridView1.Appearance.SelectedRow.BackColor = Color.Transparent;

            // Initialiser le FocusedRowHandle à InvalidRowHandle pour éviter la sélection automatique
            this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
        }

        // Événement Shown pour désélectionner quand le formulaire est affiché
        private void Form1_Shown(object sender, EventArgs e)
        {
            // Désélectionner la première ligne une fois que le formulaire est complètement chargé
            if (this.gridView1.RowCount > 0 && this.gridView1.FocusedRowHandle >= 0)
            {
                this.gridView1.ClearSelection();
                this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
            }
        }

        private void importerModeleXMLButton_Click(object sender, EventArgs e)
        {
            string filePath = null;

            // Vérifier d'abord si un fichier est sélectionné dans la grille
            // On vérifie à la fois que l'utilisateur a cliqué (_userHasClicked) ET que la ligne est focusée
            // Cela garantit que la ligne est visuellement en jaune (sélectionnée par l'utilisateur)
            if (_userHasClicked && this.gridView1.FocusedRowHandle >= 0)
            {
                var row = this.gridView1.GetRow(this.gridView1.FocusedRowHandle);
                if (row != null)
                {
                    var fullPathProperty = row.GetType().GetProperty("FullPath");
                    if (fullPathProperty != null)
                    {
                        string selectedPath = fullPathProperty.GetValue(row)?.ToString();
                        if (!string.IsNullOrEmpty(selectedPath) && File.Exists(selectedPath))
                        {
                            filePath = selectedPath;
                        }
                    }
                }
            }

            // Si aucun fichier sélectionné dans la grille, ouvrir le dialogue de fichier
            if (string.IsNullOrEmpty(filePath))
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                openFileDialog.Filter = "XML files (*.xml)|*.xml";
                openFileDialog.Title = "Sélectionner un fichier XML";
                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    filePath = openFileDialog.FileName;
                }
                else
                {
                    return; // L'utilisateur a annulé
                }
            }

            // Charger et valider le fichier XML
            string fileContent = File.ReadAllText(filePath);

            // Valider la structure XML avant de continuer
            if (!ValidateXmlFile(fileContent, filePath))
            {
                return; // La méthode ValidateXmlFile affiche déjà le MessageBox
            }

            // Mettre à jour les données XML dans le gestionnaire partagé
            XmlDataManager.UpdateXmlData(filePath, fileContent);

            // Afficher le fichier XML qui sera utilisé
            /* MessageBox.Show(
                 $"Le fichier XML suivant sera utilisé :\n\n{Path.GetFileName(filePath)}\n\nChemin complet :\n{filePath}\n\nVous allez maintenant choisir le fichier Excel à importer.",
                 "Fichier XML sélectionné",
                 MessageBoxButtons.OK,
                 MessageBoxIcon.Information
             );*/

            // Passer automatiquement à Form2 et ouvrir le dialogue Excel
            Form2 form2 = new Form2();
            form2.SetOpenExcelDialogOnShown(true); // Activer l'ouverture automatique du dialogue Excel
            this.Hide();
            form2.Show();
        }

        // Méthode pour changer le fichier XML
        private void changerFichierXMLButton_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "XML files (*.xml)|*.xml";
            openFileDialog.Title = "Sélectionner un nouveau fichier XML";
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = openFileDialog.FileName;
                string fileContent = File.ReadAllText(filePath);

                // Valider la structure XML avant de continuer
                if (!ValidateXmlFile(fileContent, filePath))
                {
                    return; // La méthode ValidateXmlFile affiche déjà le MessageBox
                }

                // Mettre à jour les données XML dans le gestionnaire partagé
                XmlDataManager.UpdateXmlData(filePath, fileContent);

                MessageBox.Show(
                    $"Fichier XML mis à jour avec succès !\n\nFichier: {Path.GetFileName(filePath)}\nContenu: {fileContent.Length} caractères",
                    "Fichier XML mis à jour",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
        }

        // Méthode pour ouvrir un nouveau formulaire
        private void ouvrirNouveauFormulaire_Click(object sender, EventArgs e)
        {
            // Créer et afficher un nouveau formulaire
            Form2 form2 = new Form2();
            form2.Show(); // Affiche le formulaire en mode non-modal
            // ou form2.ShowDialog(); // Affiche le formulaire en mode modal
        }

        private void ouvrirDossierButton_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
            {
                folderDialog.Description = "Sélectionner un dossier contenant les fichiers XML";
                folderDialog.SelectedPath = this.textEdit1.Text;

                if (folderDialog.ShowDialog() == DialogResult.OK)
                {
                    this.textEdit1.Text = folderDialog.SelectedPath;
                    // Le chargement automatique se fera via textEdit1_EditValueChanged
                }
            }
        }

        private void textEdit1_EditValueChanged(object sender, EventArgs e)
        {
            // Charger automatiquement les fichiers XML quand le chemin change (sans messages)
            LoadXmlFilesSilent();
        }

        private void gridView1_DoubleClick(object sender, EventArgs e)
        {
            var view = sender as DevExpress.XtraGrid.Views.Grid.GridView;
            if (view != null && view.FocusedRowHandle >= 0)
            {
                var row = view.GetRow(view.FocusedRowHandle);
                if (row != null)
                {
                    // Utiliser la réflexion pour obtenir la propriété FullPath
                    var fullPathProperty = row.GetType().GetProperty("FullPath");
                    if (fullPathProperty != null)
                    {
                        string filePath = fullPathProperty.GetValue(row)?.ToString();
                        if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
                        {
                            try
                            {
                                string fileContent = File.ReadAllText(filePath);

                                // Valider la structure XML avant de continuer
                                if (!ValidateXmlFile(fileContent, filePath))
                                {
                                    return; // La méthode ValidateXmlFile affiche déjà le MessageBox
                                }

                                XmlDataManager.UpdateXmlData(filePath, fileContent);

                                // Afficher le fichier XML qui sera utilisé
                                /*MessageBox.Show(
                                    $"Le fichier XML suivant sera utilisé :\n\n{Path.GetFileName(filePath)}\n\nChemin complet :\n{filePath}\n\nVous allez maintenant choisir le fichier Excel à importer.",
                                    "Fichier XML sélectionné",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Information
                                );*/

                                Form2 form2 = new Form2();
                                form2.SetOpenExcelDialogOnShown(true); // Activer l'ouverture automatique du dialogue Excel
                                this.Hide();
                                form2.Show();
                            }
                            catch (Exception ex)
                            {
                                MessageBox.Show(
                                    $"Erreur lors du chargement du fichier XML: {ex.Message}",
                                    "Erreur",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error
                                );
                            }
                        }
                    }
                }
            }
        }

        // Méthode pour charger les fichiers XML automatiquement
        private void LoadXmlFiles()
        {
            _userHasClicked = false;
            string directoryPath = this.textEdit1.Text?.Trim();
            if (string.IsNullOrWhiteSpace(directoryPath) || !Directory.Exists(directoryPath))
            {
                MessageBox.Show(
                    "Le dossier spécifié est introuvable.",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return;
            }

            string[] xmlFiles;
            try
            {
                xmlFiles = Directory.GetFiles(
                    directoryPath,
                    "*.xml",
                    SearchOption.TopDirectoryOnly
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Impossible de lire le dossier: {ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return;
            }

            if (xmlFiles.Length == 0)
            {
                MessageBox.Show(
                    "Aucun fichier XML trouvé dans le dossier.",
                    "Information",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
                return;
            }

            // Alimenter la grille avec les fichiers (Nom, Chemin)
            var rows = xmlFiles
                .Select(p => new { Name = Path.GetFileName(p), FullPath = p })
                .ToList();
            this.gridControl1.DataSource = rows;
            this.gridView1.Columns.Clear();
            this.gridView1.PopulateColumns();
            if (this.gridView1.Columns["FullPath"] != null)
            {
                this.gridView1.Columns["FullPath"].Visible = false;
            }
            if (this.gridView1.Columns["Name"] != null)
            {
                this.gridView1.Columns["Name"].Caption = "Fichier";
                this.gridView1.Columns["Name"].BestFit();
            }

            // Désélectionner immédiatement après l'assignation du DataSource
            this.gridView1.ClearSelection();
            this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
        }

        // Méthode pour charger les fichiers XML sans messages (pour le chargement automatique)
        private void LoadXmlFilesSilent()
        {
            _userHasClicked = false;
            string directoryPath = this.textEdit1.Text?.Trim();
            if (string.IsNullOrWhiteSpace(directoryPath) || !Directory.Exists(directoryPath))
            {
                // Vider la grille si le dossier n'existe pas
                this.gridControl1.DataSource = null;
                return;
            }

            string[] xmlFiles;
            try
            {
                xmlFiles = Directory.GetFiles(
                    directoryPath,
                    "*.xml",
                    SearchOption.TopDirectoryOnly
                );
            }
            catch (Exception ex)
            {
                // En cas d'erreur, vider la grille
                this.gridControl1.DataSource = null;
                return;
            }

            // Alimenter la grille avec les fichiers (Nom, Chemin)
            var rows = xmlFiles
                .Select(p => new { Name = Path.GetFileName(p), FullPath = p })
                .ToList();
            this.gridControl1.DataSource = rows;
            this.gridView1.Columns.Clear();
            this.gridView1.PopulateColumns();
            if (this.gridView1.Columns["FullPath"] != null)
            {
                this.gridView1.Columns["FullPath"].Visible = false;
            }
            if (this.gridView1.Columns["Name"] != null)
            {
                this.gridView1.Columns["Name"].Caption = "Fichier";
                this.gridView1.Columns["Name"].BestFit();
            }

            // Désélectionner immédiatement après l'assignation du DataSource
            this.gridView1.ClearSelection();
            this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
        }

        // Méthode pour désélectionner la première ligne après le chargement (gère le cas où le handle n'est pas encore créé)
        private void DeselectFirstRowAfterLoad()
        {
            if (this.IsHandleCreated)
            {
                this.BeginInvoke(
                    new Action(() =>
                    {
                        if (this.gridView1.RowCount > 0)
                        {
                            this.gridView1.ClearSelection();
                            this.gridView1.FocusedRowHandle = DevExpress
                                .XtraGrid
                                .GridControl
                                .InvalidRowHandle;
                        }
                    })
                );
            }
            else
            {
                // Utiliser un Timer si le handle n'est pas encore créé
                System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
                timer.Interval = 50;
                timer.Tick += (s, e) =>
                {
                    timer.Stop();
                    timer.Dispose();
                    if (this.gridView1.RowCount > 0)
                    {
                        this.gridView1.ClearSelection();
                        this.gridView1.FocusedRowHandle = DevExpress
                            .XtraGrid
                            .GridControl
                            .InvalidRowHandle;
                    }
                };
                timer.Start();
            }
        }

        // Événement Layout pour désélectionner automatiquement la première ligne après le rendu
        private void gridView1_Layout(object sender, EventArgs e)
        {
            // Désélectionner systématiquement toute ligne sélectionnée automatiquement
            if (!_userHasClicked && this.gridView1.FocusedRowHandle >= 0)
            {
                this.gridView1.ClearSelection();
                this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
            }
        }

        // Événement DataSourceChanged pour désélectionner quand les données changent
        private void gridView1_DataSourceChanged(object sender, EventArgs e)
        {
            // Désélectionner après un court délai pour s'assurer que la grille est prête
            System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
            timer.Interval = 10;
            timer.Tick += (s, args) =>
            {
                timer.Stop();
                timer.Dispose();
                DeselectFocusedRow();
            };
            timer.Start();
        }

        // Méthode pour désélectionner la ligne focusée
        private void DeselectFocusedRow()
        {
            if (this.gridView1.FocusedRowHandle >= 0)
            {
                this.gridView1.ClearSelection();
                this.gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
            }
        }

        // Gestionnaire d'événement pour le bouton Actualiser
        private void simpleButton2_Click(object sender, EventArgs e)
        {
            // Réinitialiser textEdit1 à la valeur par défaut
            this.textEdit1.Text = @"C:\\Users\\pc\\source\\repos\\import_excel";
            LoadXmlFiles();
        }

        // Gestionnaire d'événement pour colorer la ligne sélectionnée en jaune
        private void gridView1_RowStyle(
            object sender,
            DevExpress.XtraGrid.Views.Grid.RowStyleEventArgs e
        )
        {
            DevExpress.XtraGrid.Views.Grid.GridView view =
                sender as DevExpress.XtraGrid.Views.Grid.GridView;
            if (view != null && e.RowHandle >= 0)
            {
                // Ne colorer en jaune que si l'utilisateur a cliqué manuellement
                if (
                    _userHasClicked
                    && (view.IsRowSelected(e.RowHandle) || view.FocusedRowHandle == e.RowHandle)
                )
                {
                    // Utiliser HighPriority pour que notre style prenne le dessus
                    e.HighPriority = true;
                    e.Appearance.BackColor = Color.Yellow;
                    e.Appearance.ForeColor = Color.Black;
                }
                // Si l'utilisateur n'a pas encore cliqué et qu'une ligne est sélectionnée automatiquement, la désélectionner
                else if (
                    !_userHasClicked
                    && (view.IsRowSelected(e.RowHandle) || view.FocusedRowHandle == e.RowHandle)
                )
                {
                    // Forcer la désélection dans le style
                    e.HighPriority = true;
                    e.Appearance.BackColor = Color.White;
                    // Désélectionner programmatiquement aussi
                    view.ClearSelection();
                    view.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
                }
            }
        }

        // Variable pour suivre si l'utilisateur a déjà cliqué manuellement
        private bool _userHasClicked = false;

        // Gestionnaire pour rafraîchir l'affichage quand la ligne focus change
        private void gridView1_FocusedRowChanged(
            object sender,
            DevExpress.XtraGrid.Views.Base.FocusedRowChangedEventArgs e
        )
        {
            DevExpress.XtraGrid.Views.Grid.GridView view =
                sender as DevExpress.XtraGrid.Views.Grid.GridView;
            if (view != null)
            {
                // Si l'utilisateur n'a pas encore cliqué et qu'une ligne est sélectionnée automatiquement, la désélectionner
                if (!_userHasClicked && e.FocusedRowHandle >= 0 && e.PrevFocusedRowHandle < 0)
                {
                    // Désélectionner immédiatement toute sélection automatique
                    view.ClearSelection();
                    view.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
                    return;
                }

                // Rafraîchir la ligne précédente et la nouvelle ligne
                if (e.PrevFocusedRowHandle >= 0)
                {
                    view.RefreshRow(e.PrevFocusedRowHandle);
                }
                if (e.FocusedRowHandle >= 0)
                {
                    view.RefreshRow(e.FocusedRowHandle);
                }
            }
        }

        // Gestionnaire pour rafraîchir l'affichage quand on clique sur une ligne
        private void gridView1_RowClick(
            object sender,
            DevExpress.XtraGrid.Views.Grid.RowClickEventArgs e
        )
        {
            DevExpress.XtraGrid.Views.Grid.GridView view =
                sender as DevExpress.XtraGrid.Views.Grid.GridView;
            if (view != null && e.RowHandle >= 0)
            {
                // Marquer que l'utilisateur a cliqué manuellement - permettre maintenant les sélections
                _userHasClicked = true;

                // Rafraîchir la ligne cliquée pour appliquer la couleur jaune immédiatement
                view.RefreshRow(e.RowHandle);
            }
        }

        // Valide le fichier XML en vérifiant d'abord qu'il peut être parsé, puis sa structure
        private bool ValidateXmlFile(string xmlContent, string filePath)
        {
            try
            {
                // 1. Vérifier que le fichier peut être parsé en XML
                XmlDocument xmlDoc = new XmlDocument();
                try
                {
                    xmlDoc.LoadXml(xmlContent);
                }
                catch (XmlException xmlEx)
                {
                    MessageBox.Show(
                        "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                        "Structure XML incorrecte",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                // 2. Valider la structure du XML
                return ValidateXmlStructure(xmlDoc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                    "Structure XML incorrecte",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
        }

        // Valide la structure du fichier XML selon le format attendu
        private bool ValidateXmlStructure(XmlDocument xmlDoc)
        {
            try
            {
                // 1. Vérifier que l'élément racine est "modele"
                if (xmlDoc.DocumentElement == null || xmlDoc.DocumentElement.Name != "modele")
                {
                    MessageBox.Show(
                        "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                        "Structure XML incorrecte",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                // 2. Vérifier que l'élément <colonnes> existe
                XmlNode colonnesNode = xmlDoc.SelectSingleNode("//modele/colonnes");
                if (colonnesNode == null)
                {
                    MessageBox.Show(
                        "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                        "Structure XML incorrecte",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                // 3. Vérifier qu'il y a au moins un élément <colonne>
                XmlNodeList colonneNodes = colonnesNode.SelectNodes("colonne");
                if (colonneNodes == null || colonneNodes.Count == 0)
                {
                    MessageBox.Show(
                        "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                        "Structure XML incorrecte",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                // 4. Vérifier que chaque <colonne> a les attributs obligatoires
                List<string> missingAttributes = new List<string>();
                for (int i = 0; i < colonneNodes.Count; i++)
                {
                    XmlNode colonneNode = colonneNodes[i];
                    List<string> missing = new List<string>();

                    if (
                        colonneNode.Attributes["nom"] == null
                        || string.IsNullOrWhiteSpace(colonneNode.Attributes["nom"].Value)
                    )
                    {
                        missing.Add("nom");
                    }
                    if (
                        colonneNode.Attributes["type"] == null
                        || string.IsNullOrWhiteSpace(colonneNode.Attributes["type"].Value)
                    )
                    {
                        missing.Add("type");
                    }
                    if (
                        colonneNode.Attributes["nullable"] == null
                        || string.IsNullOrWhiteSpace(colonneNode.Attributes["nullable"].Value)
                    )
                    {
                        missing.Add("nullable");
                    }

                    if (missing.Count > 0)
                    {
                        string colonneInfo =
                            colonneNode.Attributes["nom"] != null
                                ? $"Colonne '{colonneNode.Attributes["nom"].Value}'"
                                : $"Colonne #{i + 1}";
                        missingAttributes.Add(
                            $"{colonneInfo} : attributs manquants ({string.Join(", ", missing)})"
                        );
                    }
                }

                if (missingAttributes.Count > 0)
                {
                    MessageBox.Show(
                        "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                        "Structure XML incorrecte",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                // Structure valide
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "❌ Structure XML invalide.\n\nMerci de télécharger le format XML correct.",
                    "Structure XML incorrecte",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
        }
    }
}
