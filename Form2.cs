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
using MySql.Data.MySqlClient;
using Newtonsoft.Json;
using OfficeOpenXml;

namespace import_excel
{
    public partial class Form2 : AtooERP.deskTopModel.deskTopModelForm.deskTopModelFormState
    {
        private List<InvalidCell> _invalidCells = new List<InvalidCell>(); // Liste des cellules invalides
        private List<DuplicateRow> _duplicateRows = new List<DuplicateRow>(); // Liste des lignes dupliquées
        private string _lastExcelFilePath; // Dernier fichier Excel ouvert pour actualisation
        private DataTable _currentDataTable; // Données actuellement liées à la grille
        private List<ColumnConfig> _lastColumnsConfig; // Configuration des colonnes en cours
        private bool _openExcelDialogOnShown = false; // Indique si on doit ouvrir automatiquement le dialogue Excel

        // Classe pour stocker les informations des cellules invalides
        public class InvalidCell
        {
            public int RowIndex { get; set; }
            public int ColumnIndex { get; set; }
            public string ColumnName { get; set; }
            public string CellValue { get; set; }
            public string ErrorReason { get; set; }
        }

        // Type de duplication
        public enum DuplicateType
        {
            FullRow, // Ligne complète dupliquée (toutes les colonnes identiques)
            ColumnValue, // Valeur dupliquée dans une colonne spécifique
        }

        // Classe pour stocker les informations des lignes dupliquées
        public class DuplicateRow
        {
            public int RowIndex { get; set; }
            public string RowKey { get; set; } // Clé de la ligne (concaténation des valeurs) ou valeur de colonne
            public List<int> DuplicateRowIndices { get; set; } // Indices des autres lignes dupliquées
            public string DuplicateInfo { get; set; } // Informations sur les doublons
            public DuplicateType Type { get; set; } // Type de duplication
            public string ColumnName { get; set; } // Nom de la colonne (pour ColumnValue uniquement)
        }

        // Revalidation immédiate à chaque modification de cellule
        private void GridView1_CellValueChanged(
            object sender,
            DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e
        )
        {
            try
            {
                if (_currentDataTable == null || _lastColumnsConfig == null)
                    return;

                int rowIndex = e.RowHandle;
                int colIndex = e.Column.AbsoluteIndex;

                if (rowIndex < 0 || colIndex < 0)
                    return;

                // Retirer les anciennes erreurs pour cette cellule
                _invalidCells.RemoveAll(c => c.RowIndex == rowIndex && c.ColumnIndex == colIndex);

                // Récupérer la valeur et la config attendue
                object cellValue = _currentDataTable.Rows[rowIndex][colIndex];
                ColumnConfig columnConfig =
                    colIndex < _lastColumnsConfig.Count ? _lastColumnsConfig[colIndex] : null;
                if (columnConfig == null)
                    return;

                string error = GetValidationError(cellValue, columnConfig);
                if (!string.IsNullOrEmpty(error))
                {
                    _invalidCells.Add(
                        new InvalidCell
                        {
                            RowIndex = rowIndex,
                            ColumnIndex = colIndex,
                            ColumnName = columnConfig.Name,
                            CellValue = cellValue?.ToString() ?? "NULL",
                            ErrorReason = error,
                        }
                    );
                }

                // Re-détecter les doublons car la modification peut avoir changé les doublons
                DetectDuplicateRows(_currentDataTable, _lastColumnsConfig);

                // Rafraîchir la ligne entière pour mettre à jour les couleurs des doublons
                gridView1.RefreshRow(rowIndex);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur CellValueChanged: {ex.Message}");
            }
        }

        public Form2()
        {
            this.titre.Text = "Import from Excel";
            InitializeComponent();
            // Définir la licence pour EPPlus (non commercial) - nouvelle syntaxe EPPlus 8+
            ExcelPackage.License.SetNonCommercialPersonal("Import Excel Application");

            // Configuration du GridView: autoriser le focus cellule pour l'édition
            gridView1.OptionsSelection.EnableAppearanceFocusedCell = true;
            gridView1.OptionsSelection.EnableAppearanceFocusedRow = false;
            gridView1.OptionsSelection.MultiSelect = false;
            gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;

            // Configuration pour optimiser l'affichage sur toute la fenêtre
            gridControl1.Dock = DockStyle.Fill;
            gridView1.OptionsView.ColumnAutoWidth = false; // Désactiver pour permettre le BestFit et le scroll horizontal
            gridView1.HorzScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;

            // Lignes et panneau
            gridView1.OptionsView.ShowHorizontalLines = DevExpress.Utils.DefaultBoolean.True;
            gridView1.OptionsView.ShowVerticalLines = DevExpress.Utils.DefaultBoolean.True;
            gridView1.OptionsView.ShowGroupPanel = false;
            gridView1.OptionsView.ShowIndicator = true;
            gridView1.OptionsView.ShowFilterPanel = false;
            gridView1.OptionsView.ShowFooter = false;

            // Désactiver le filtrage sur les colonnes
            gridView1.OptionsView.ShowAutoFilterRow = false;
            gridView1.OptionsFilter.AllowFilterEditor = false;

            // Configuration pour permettre le redimensionnement des colonnes et le scroll horizontal
            gridView1.OptionsCustomization.AllowColumnResizing = true;
            gridView1.OptionsCustomization.AllowQuickHideColumns = false;
            gridView1.OptionsCustomization.AllowGroup = false;

            // Configuration supplémentaire pour améliorer l'affichage
            gridView1.RowHeight = 25; // Augmenter la hauteur des lignes pour plus de lisibilité
            gridView1.OptionsView.RowAutoHeight = false; // Désactiver pour des lignes uniformes

            // Améliorer l'apparence générale
            gridView1.OptionsView.EnableAppearanceEvenRow = true;
            gridView1.Appearance.EvenRow.BackColor = Color.FromArgb(248, 248, 248); // Couleur alternée douce
            gridView1.Appearance.HeaderPanel.Font = new Font(
                gridView1.Appearance.HeaderPanel.Font,
                FontStyle.Bold
            );
            gridView1.Appearance.HeaderPanel.TextOptions.HAlignment = DevExpress
                .Utils
                .HorzAlignment
                .Center;

            // Activer l'édition
            gridView1.OptionsBehavior.Editable = true;
            gridView1.OptionsBehavior.ReadOnly = false;

            // Améliorer l'apparence des cellules
            gridView1.Appearance.Row.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Center;
            gridView1.Appearance.Row.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;

            // Ajouter l'événement pour colorer uniquement les cellules invalides
            gridView1.RowCellStyle += GridView1_RowCellStyle;

            // Autoriser l'ouverture de l'éditeur au clic pour éditer directement
            gridView1.OptionsBehavior.EditorShowMode = DevExpress.Utils.EditorShowMode.Click;

            // Revalider à la volée lorsque la valeur d'une cellule change
            gridView1.CellValueChanged += GridView1_CellValueChanged;

            // Garder le TextBox XML visible par défaut
            xmlContentTextBox.Visible = true;
            xmlContentTextBox.Text =
                "Zone d'affichage du contenu XML - Cliquez sur 'Upload' pour charger un fichier XML";

            // Forcer le refresh du TextBox pour s'assurer qu'il affiche le texte
            xmlContentTextBox.Refresh();
            xmlContentTextBox.Invalidate();

            // Debug: Vérifier l'état du TextBox
            System.Diagnostics.Debug.WriteLine($"TextBox Visible: {xmlContentTextBox.Visible}");
            System.Diagnostics.Debug.WriteLine(
                $"TextBox Text Length: {xmlContentTextBox.Text?.Length ?? 0}"
            );
            System.Diagnostics.Debug.WriteLine($"TextBox Location: {xmlContentTextBox.Location}");
            System.Diagnostics.Debug.WriteLine($"TextBox Size: {xmlContentTextBox.Size}");

            // Ajouter l'événement Load pour définir le texte après le chargement du designer
            this.Load += Form2_Load;
            // Ajouter l'événement Shown pour ouvrir automatiquement le dialogue Excel si nécessaire
            this.Shown += Form2_Shown;
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            // Masquer le TextBox XML par défaut
            xmlContentTextBox.Visible = false;

            // S'assurer que le TextBox est configuré correctement
            xmlContentTextBox.Multiline = true;
            xmlContentTextBox.ScrollBars = ScrollBars.Both;
            xmlContentTextBox.ReadOnly = true;
            xmlContentTextBox.BackColor = Color.LightYellow;
            xmlContentTextBox.Font = new Font("Consolas", 9F);
            xmlContentTextBox.WordWrap = false;

            // Vérifier si un fichier XML a été chargé et afficher les attributs automatiquement
            if (XmlDataManager.HasXmlData)
            {
                try
                {
                    // Attendre un court délai pour s'assurer que la fenêtre est complètement chargée
                    Timer delayTimer = new Timer();
                    delayTimer.Interval = 100; // 100ms de délai
                    delayTimer.Tick += (s, args) =>
                    {
                        delayTimer.Stop();
                        delayTimer.Dispose();

                        // Analyser et afficher les attributs
                        var attributesInfo = AnalyzeXmlAttributes(XmlDataManager.XmlContent);
                        DisplayAttributesInfo(
                            attributesInfo,
                            Path.GetFileName(XmlDataManager.XmlFilePath)
                        );

                        // Mettre à jour le titre de la fenêtre
                        this.Text =
                            $"Formulaire 2 - XML: {Path.GetFileName(XmlDataManager.XmlFilePath)}";

                        System.Diagnostics.Debug.WriteLine(
                            "✅ Attributs affichés automatiquement au chargement de Form2"
                        );
                    };
                    delayTimer.Start();
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Erreur lors de l'affichage automatique des attributs: {ex.Message}"
                    );
                }
            }
        }

        private void Form2_Shown(object sender, EventArgs e)
        {
            // Ouvrir automatiquement le dialogue Excel si demandé
            if (_openExcelDialogOnShown)
            {
                _openExcelDialogOnShown = false; // Réinitialiser le flag
                // Utiliser un Timer pour s'assurer que la fenêtre est complètement affichée
                Timer delayTimer = new Timer();
                delayTimer.Interval = 100; // 100ms de délai
                delayTimer.Tick += (s, args) =>
                {
                    delayTimer.Stop();
                    delayTimer.Dispose();
                    // Appeler directement uploadButton_Click pour ouvrir le dialogue Excel
                    uploadButton_Click(sender, e);
                };
                delayTimer.Start();
            }
        }

        // Méthode publique pour activer l'ouverture automatique du dialogue Excel
        public void SetOpenExcelDialogOnShown(bool value)
        {
            _openExcelDialogOnShown = value;
        }

        public Form2(string xmlContent)
            : this()
        {
            // Cette méthode est maintenant obsolète car nous utilisons XmlDataManager
            // Mais nous la gardons pour la compatibilité
            XmlDataManager.UpdateXmlContent(xmlContent);
        }

        // Méthode helper pour retourner vers Form1 (utilisée par le bouton retour et après exécution réussie)
        private void ReturnToForm1(bool fromExecution = false)
        {
            // Afficher une boîte de dialogue de confirmation pour l'enregistrement
            MessageBoxButtons buttons = fromExecution
                ? MessageBoxButtons.YesNo
                : MessageBoxButtons.YesNoCancel;

            DialogResult result = MessageBox.Show(
                "Voulez-vous enregistrer ?",
                "Confirmation",
                buttons,
                MessageBoxIcon.Question
            );

            // Traiter la réponse de l'utilisateur
            if (result == DialogResult.Yes)
            {
                // L'utilisateur a choisi "Oui" → enregistrer puis retourner au Form1
                bool enregistrementReussi = EnregistrerDonnees();
                if (enregistrementReussi)
                {
                    // Enregistrement réussi → retourner au Form1
                    Form1 form1 = new Form1();
                    this.Hide();
                    form1.Show();
                }
                // Si l'enregistrement a échoué ou a été annulé, on reste sur Form2
            }
            else if (result == DialogResult.No)
            {
                // L'utilisateur a choisi "Non" → retourner au Form1 sans enregistrer
                Form1 form1 = new Form1();
                this.Hide();
                form1.Show();
            }
            // Si l'utilisateur a choisi "Annuler" (uniquement si fromExecution = false), on ne fait rien (reste sur Form2)
        }

        private void retourForm1Button_Click(object sender, EventArgs e)
        {
            // Utiliser la méthode helper qui gère déjà la confirmation d'enregistrement
            ReturnToForm1();
        }

        // Méthode pour changer le fichier XML depuis Form2
        private void changerFichierXMLButton_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "XML files (*.xml)|*.xml";
            openFileDialog.Title = "Sélectionner un nouveau fichier XML";
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string filePath = openFileDialog.FileName;
                string fileContent = File.ReadAllText(filePath);

                // Mettre à jour les données XML dans le gestionnaire partagé
                XmlDataManager.UpdateXmlData(filePath, fileContent);

                // Analyser et afficher les attributs et contraintes
                var attributesInfo = AnalyzeXmlAttributes(fileContent);
                DisplayAttributesInfo(attributesInfo, Path.GetFileName(filePath));

                // Mettre à jour le titre de la fenêtre
                this.Text = $"Formulaire 2 - XML: {Path.GetFileName(filePath)}";

                System.Diagnostics.Debug.WriteLine(
                    $"✅ Fichier XML chargé depuis 'Changer Fichier XML': {filePath}"
                );
            }
        }

        private void uploadButton_Click(object sender, EventArgs e)
        {
            // Vérifier si le fichier XML a été modifié et le recharger si nécessaire
            XmlDataManager.ReloadIfModified();

            // Vérifier qu'un fichier XML est disponible
            if (!XmlDataManager.HasXmlData)
            {
                MessageBox.Show(
                    "Aucun contenu XML n'est disponible. Veuillez d'abord charger un fichier XML depuis Form1.",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return;
            }

            // Nettoyer les données précédentes avant de charger un nouveau fichier
            ClearPreviousData();

            // Ouvrir une boîte de dialogue pour sélectionner un fichier Excel
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter =
                "Fichiers Excel (*.xlsx;*.xls)|*.xlsx;*.xls|Tous les fichiers (*.*)|*.*";
            openFileDialog.Title = "Sélectionner un fichier Excel";

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                string excelFilePath = openFileDialog.FileName;
                _lastExcelFilePath = excelFilePath;

                // Utiliser le contenu XML depuis XmlDataManager
                string xmlContent = XmlDataManager.XmlContent;

                if (!string.IsNullOrEmpty(xmlContent))
                {
                    // Sauvegarder temporairement le contenu XML dans un fichier
                    string tempXmlPath = Path.GetTempFileName() + ".xml";
                    File.WriteAllText(tempXmlPath, xmlContent);

                    try
                    {
                        // Afficher un écran d'attente si possible (DevExpress) sinon curseur d'attente
                        ShowBusy("Veuillez patienter", "Traitement du fichier...");

                        // Traiter les fichiers XML et Excel
                        ProcessXmlAndExcelFiles(tempXmlPath, excelFilePath);
                    }
                    finally
                    {
                        // Fermer l'écran d'attente et supprimer le fichier temporaire
                        HideBusy();

                        if (File.Exists(tempXmlPath))
                        {
                            File.Delete(tempXmlPath);
                        }
                    }
                }
            }
        }

        // Bouton Valider contraintes: relancer le traitement avec le même Excel et l'XML courant
        private void validerContraintesButton_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("=== validerContraintesButton_Click appelé ===");
            try
            {
                // Cas 1: on a déjà des données modifiées dans la grille → revalider ces valeurs
                System.Diagnostics.Debug.WriteLine(
                    $"Cas 1: _currentDataTable != null: {_currentDataTable != null}, _lastColumnsConfig != null: {_lastColumnsConfig != null}"
                );
                if (_currentDataTable != null && _lastColumnsConfig != null)
                {
                    // S'assurer que l'édition en cours est validée
                    gridView1.CloseEditor();
                    gridView1.UpdateCurrentRow();

                    // Rejouer la validation sur les données actuelles
                    _invalidCells.Clear();
                    _duplicateRows.Clear();
                    ValidateDataAndColorColumns(_currentDataTable, _lastColumnsConfig);
                    DebugValidationResults(_currentDataTable, _lastColumnsConfig);
                    gridView1.RefreshData();

                    int totalErrors = _invalidCells != null ? _invalidCells.Count : 0;
                    int totalDuplicates = _duplicateRows != null ? _duplicateRows.Count : 0;

                    System.Diagnostics.Debug.WriteLine(
                        $"Validation terminée: {totalErrors} erreurs, {totalDuplicates} doublons"
                    );

                    if (totalErrors > 0 || totalDuplicates > 0)
                    {
                        // Afficher le détail des erreurs comme lors de l'import
                        System.Diagnostics.Debug.WriteLine("Affichage du popup d'erreurs");
                        ShowValidationErrorsPopup(_lastColumnsConfig);
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "Aucune erreur, affichage du message de succès"
                        );
                        MessageBox.Show(
                            $"✅ Toutes les cellules respectent les contrôles de saisie XML !\n\n📊 {_currentDataTable.Rows.Count} lignes validées.\n✅ Aucune ligne dupliquée détectée.",
                            "Validation réussie",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information
                        );
                    }
                    return;
                }

                // Cas 2: pas encore de données en mémoire → retomber sur le flux d'import
                System.Diagnostics.Debug.WriteLine(
                    $"Cas 2: _lastExcelFilePath = '{_lastExcelFilePath}'"
                );
                if (
                    string.IsNullOrWhiteSpace(_lastExcelFilePath)
                    || !File.Exists(_lastExcelFilePath)
                )
                {
                    System.Diagnostics.Debug.WriteLine("Aucun fichier Excel mémorisé");
                    MessageBox.Show(
                        "Aucun fichier Excel mémorisé. Veuillez utiliser d'abord le bouton Upload.",
                        "Mettre à jour",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    return;
                }

                XmlDataManager.ReloadIfModified();
                if (!XmlDataManager.HasXmlData)
                {
                    MessageBox.Show(
                        "Aucun contenu XML n'est disponible. Veuillez charger un fichier XML.",
                        "Mettre à jour",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return;
                }

                string tempXmlPath = Path.GetTempFileName() + ".xml";
                File.WriteAllText(tempXmlPath, XmlDataManager.XmlContent);
                try
                {
                    ShowBusy("Veuillez patienter", "Actualisation et revalidation...");
                    ProcessXmlAndExcelFiles(tempXmlPath, _lastExcelFilePath);
                }
                finally
                {
                    HideBusy();
                    if (File.Exists(tempXmlPath))
                        File.Delete(tempXmlPath);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"EXCEPTION dans validerContraintesButton_Click: {ex}"
                );
                System.Diagnostics.Debug.WriteLine($"Stack trace: {ex.StackTrace}");
                MessageBox.Show(
                    $"Erreur lors de l'actualisation: {ex.Message}\n\nDétails: {ex}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Afficher les erreurs de validation existantes dans _invalidCells sous forme détaillée
        // Utilise la même logique que lors du chargement du fichier Excel
        private void ShowValidationErrorsPopup(
            System.Collections.Generic.IList<ColumnConfig> columns
        )
        {
            int totalErrors = _invalidCells != null ? _invalidCells.Count : 0;
            int totalDuplicates = _duplicateRows != null ? _duplicateRows.Count : 0;

            System.Diagnostics.Debug.WriteLine(
                $"ShowValidationErrorsPopup: {totalErrors} erreurs, {totalDuplicates} doublons"
            );

            // Utiliser la même logique que lors du chargement du fichier Excel
            if (totalErrors > 0 || totalDuplicates > 0)
            {
                ShowBusy("Veuillez patienter", "Préparation de l'affichage des erreurs...");
                try
                {
                    var report = BuildValidationErrorsReport(columns);
                    string title = "⚠️ Contraintes XML non respectées";
                    if (_duplicateRows.Count > 0)
                    {
                        int fullRowCount = _duplicateRows.Count(d =>
                            d.Type == DuplicateType.FullRow
                        );
                        int columnValueCount = _duplicateRows.Count(d =>
                            d.Type == DuplicateType.ColumnValue
                        );
                        if (fullRowCount > 0 && columnValueCount > 0)
                        {
                            title +=
                                " et doublons détectés (lignes complètes + valeurs de colonnes)";
                        }
                        else if (fullRowCount > 0)
                        {
                            title += " et lignes complètes dupliquées détectées";
                        }
                        else if (columnValueCount > 0)
                        {
                            title += " et valeurs de colonnes dupliquées détectées";
                        }
                    }
                    ShowScrollablePopup(title, report);
                }
                finally
                {
                    HideBusy();
                }
            }
            else
            {
                System.Diagnostics.Debug.WriteLine(
                    "ShowValidationErrorsPopup: aucune erreur à afficher"
                );
            }
        }

        // Construit le rapport détaillé des erreurs à partir de _invalidCells
        private string BuildValidationErrorsReport(
            System.Collections.Generic.IList<ColumnConfig> columns
        )
        {
            var detailsBuilder = new System.Text.StringBuilder();
            detailsBuilder.AppendLine("🔴 VALEURS QUI NE RESPECTENT PAS LES CONTRAINTES XML :");
            detailsBuilder.AppendLine();

            var groupedByColumn = _invalidCells.GroupBy(c => c.ColumnName);

            int totalErrors = _invalidCells.Count;
            int totalFullRowDuplicates = _duplicateRows.Count(d => d.Type == DuplicateType.FullRow);
            int totalColumnValueDuplicates = _duplicateRows.Count(d =>
                d.Type == DuplicateType.ColumnValue
            );
            int totalDuplicates = _duplicateRows.Count;
            detailsBuilder.AppendLine("📊 RÉSUMÉ GLOBAL :");
            if (totalErrors > 0)
            {
                detailsBuilder.AppendLine($"   • Total d'erreurs de validation : {totalErrors}");
            }
            if (totalDuplicates > 0)
            {
                detailsBuilder.AppendLine($"   • Total de doublons : {totalDuplicates}");
            }
            if (totalFullRowDuplicates > 0)
            {
                detailsBuilder.AppendLine(
                    $"     - Lignes complètes dupliquées : {totalFullRowDuplicates}"
                );
            }
            if (totalColumnValueDuplicates > 0)
            {
                detailsBuilder.AppendLine(
                    $"     - Valeurs de colonnes dupliquées : {totalColumnValueDuplicates}"
                );
            }
            detailsBuilder.AppendLine(new string('═', 60));

            var columnOrder = columns
                .Select((c, i) => new { c.Name, Index = i })
                .ToDictionary(x => x.Name, x => x.Index, System.StringComparer.OrdinalIgnoreCase);

            foreach (
                var columnGroup in groupedByColumn
                    .OrderBy(g =>
                        columnOrder.ContainsKey(g.Key) ? columnOrder[g.Key] : int.MaxValue
                    )
                    .ThenBy(g => g.Key)
            )
            {
                string columnName = columnGroup.Key;
                int columnErrorCount = columnGroup.Count();
                detailsBuilder.AppendLine(
                    $"📋 COLONNE '{columnName}' ({columnErrorCount} erreur{(columnErrorCount > 1 ? "s" : "")}) :"
                );

                var groupedByErrorType = columnGroup.GroupBy(c => c.ErrorReason);
                foreach (var errorGroup in groupedByErrorType.OrderBy(g => g.Key))
                {
                    string errorType = errorGroup.Key;
                    int errorCount = errorGroup.Count();
                    detailsBuilder.AppendLine(
                        $"   ❌ {errorType} ({errorCount} erreur{(errorCount > 1 ? "s" : "")}) :"
                    );

                    var affectedRows = errorGroup.OrderBy(c => c.RowIndex).Take(10);
                    foreach (var cell in affectedRows)
                    {
                        detailsBuilder.AppendLine(
                            $"      • Ligne {cell.RowIndex + 1} : '{cell.CellValue}'"
                        );
                    }
                    if (errorCount > 10)
                    {
                        detailsBuilder.AppendLine(
                            $"      ... et {errorCount - 10} autre{(errorCount - 10 > 1 ? "s" : "")} erreur{(errorCount - 10 > 1 ? "s" : "")}"
                        );
                    }

                    detailsBuilder.Append("      💡 Contrainte attendue : ");
                    if (errorType.Contains("vide"))
                    {
                        detailsBuilder.AppendLine("Cellule vide non autorisée");
                    }
                    else if (errorType.Contains("obligatoire"))
                    {
                        detailsBuilder.AppendLine("Valeur obligatoire (nullable='not null')");
                    }
                    else if (errorType.Contains("nombre entier"))
                    {
                        detailsBuilder.AppendLine("Type 'number' attendu");
                    }
                    else if (errorType.Contains("nombre décimal"))
                    {
                        detailsBuilder.AppendLine("Type 'double' ou 'decimal' attendu");
                    }
                    else if (errorType.Contains("date"))
                    {
                        detailsBuilder.AppendLine("Format de date valide attendu");
                    }
                    else if (
                        errorType.Contains("booléen")
                        || errorType.Contains("Type 'bool'")
                        || errorType.Contains("Type 'boolean'")
                        || (
                            errorType.Contains("valeur reçue")
                            && IsBooleanColumn(columnName, columns)
                        )
                    )
                    {
                        // Détecter le format utilisé dans la colonne
                        string formatSuggestion = "( true , false )";

                        // Essayer d'extraire le format du message d'erreur
                        if (errorType.Contains("( vrai , faux )"))
                        {
                            formatSuggestion = "( vrai , faux )";
                        }
                        else if (errorType.Contains("( 1 , 0 )"))
                        {
                            formatSuggestion = "( 1 , 0 )";
                        }
                        else if (errorType.Contains("( true , false )"))
                        {
                            formatSuggestion = "( true , false )";
                        }
                        // Sinon, détecter le format dans la colonne
                        else if (_currentDataTable != null && columns != null)
                        {
                            var columnConfig = columns.FirstOrDefault(c => c.Name == columnName);
                            if (
                                columnConfig != null
                                && (
                                    columnConfig.Type.ToLower() == "bool"
                                    || columnConfig.Type.ToLower() == "boolean"
                                )
                            )
                            {
                                int columnIndex = columns.IndexOf(columnConfig);
                                if (
                                    columnIndex >= 0
                                    && columnIndex < _currentDataTable.Columns.Count
                                )
                                {
                                    formatSuggestion = DetectBooleanFormatInColumn(
                                        _currentDataTable,
                                        columnIndex,
                                        columnName
                                    );
                                }
                            }
                        }
                        // Fallback : utiliser la valeur de la première cellule
                        else if (errorGroup.Any())
                        {
                            var firstCell = errorGroup.First();
                            formatSuggestion = GetBooleanFormatSuggestion(firstCell.CellValue);
                        }

                        detailsBuilder.AppendLine($"Type 'bool' attendu {formatSuggestion}");
                    }
                    else if (errorType.Contains("string"))
                    {
                        detailsBuilder.AppendLine("Type 'string' attendu");
                    }
                    else if (errorType.Contains("email"))
                    {
                        detailsBuilder.AppendLine("Format email valide attendu");
                    }
                    else
                    {
                        detailsBuilder.AppendLine("Vérifier le format de la donnée");
                    }
                }

                detailsBuilder.AppendLine(new string('─', 60));
            }

            // Ajouter la section des lignes dupliquées
            if (_duplicateRows.Count > 0)
            {
                // Séparer les deux types de doublons
                var fullRowDuplicates = _duplicateRows
                    .Where(d => d.Type == DuplicateType.FullRow)
                    .ToList();
                var columnValueDuplicates = _duplicateRows
                    .Where(d => d.Type == DuplicateType.ColumnValue)
                    .ToList();

                if (fullRowDuplicates.Count > 0)
                {
                    detailsBuilder.AppendLine();
                    detailsBuilder.AppendLine("🟠 LIGNES COMPLÈTES DUPLIQUÉES :");
                    detailsBuilder.AppendLine();
                    detailsBuilder.AppendLine(
                        $"📊 Total de lignes complètes dupliquées : {fullRowDuplicates.Count}"
                    );
                    detailsBuilder.AppendLine(new string('═', 60));

                    // Grouper les doublons par clé pour éviter les répétitions
                    var groupedDuplicates = fullRowDuplicates
                        .GroupBy(d => d.RowKey)
                        .OrderBy(g => g.Min(d => d.RowIndex));

                    foreach (var duplicateGroup in groupedDuplicates)
                    {
                        var allRowIndices = duplicateGroup
                            .Select(d => d.RowIndex)
                            .OrderBy(idx => idx)
                            .ToList();

                        detailsBuilder.AppendLine(
                            $"📋 Groupe de lignes complètes dupliquées ({allRowIndices.Count} ligne(s)) :"
                        );
                        detailsBuilder.AppendLine(
                            $"   • Lignes concernées : {string.Join(", ", allRowIndices.Select(idx => idx + 1))}"
                        );
                        var firstDuplicate = duplicateGroup.First();
                        if (!string.IsNullOrEmpty(firstDuplicate.DuplicateInfo))
                        {
                            detailsBuilder.AppendLine(
                                $"   • Détails : {firstDuplicate.DuplicateInfo}"
                            );
                        }

                        detailsBuilder.AppendLine(new string('─', 60));
                    }
                }

                if (columnValueDuplicates.Count > 0)
                {
                    detailsBuilder.AppendLine();
                    detailsBuilder.AppendLine("🩷 VALEURS DUPLIQUÉES DANS LES COLONNES :");
                    detailsBuilder.AppendLine();
                    detailsBuilder.AppendLine(
                        $"📊 Total de valeurs dupliquées : {columnValueDuplicates.Count}"
                    );
                    detailsBuilder.AppendLine(new string('═', 60));

                    // Grouper par colonne
                    var groupedByColumnForDuplicates = columnValueDuplicates
                        .GroupBy(d => d.ColumnName)
                        .OrderBy(g => g.Key);

                    foreach (var columnGroup in groupedByColumnForDuplicates)
                    {
                        detailsBuilder.AppendLine($"📋 Colonne '{columnGroup.Key}' :");

                        // Grouper par valeur
                        var groupedByValue = columnGroup
                            .GroupBy(d => d.RowKey)
                            .OrderBy(g => g.Min(d => d.RowIndex));

                        foreach (var valueGroup in groupedByValue)
                        {
                            var allRowIndices = valueGroup
                                .Select(d => d.RowIndex)
                                .OrderBy(idx => idx)
                                .ToList();

                            var firstDuplicate = valueGroup.First();
                            detailsBuilder.AppendLine(
                                $"   • Valeur dupliquée aux lignes : {string.Join(", ", allRowIndices.Select(idx => idx + 1))}"
                            );
                            if (!string.IsNullOrEmpty(firstDuplicate.DuplicateInfo))
                            {
                                detailsBuilder.AppendLine($"     {firstDuplicate.DuplicateInfo}");
                            }
                        }

                        detailsBuilder.AppendLine(new string('─', 60));
                    }
                }
            }

            return detailsBuilder.ToString();
        }

        // Construit le rapport des lignes dupliquées
        private string BuildDuplicateRowsReport(
            System.Collections.Generic.IList<ColumnConfig> columns
        )
        {
            var detailsBuilder = new System.Text.StringBuilder();

            // Séparer les deux types de doublons
            var fullRowDuplicates = _duplicateRows
                .Where(d => d.Type == DuplicateType.FullRow)
                .ToList();
            var columnValueDuplicates = _duplicateRows
                .Where(d => d.Type == DuplicateType.ColumnValue)
                .ToList();

            detailsBuilder.AppendLine("🟡 DOUBLONS DÉTECTÉS :");
            detailsBuilder.AppendLine();
            if (fullRowDuplicates.Count > 0)
            {
                detailsBuilder.AppendLine(
                    $"📊 Total de lignes complètes dupliquées : {fullRowDuplicates.Count}"
                );
            }
            if (columnValueDuplicates.Count > 0)
            {
                detailsBuilder.AppendLine(
                    $"📊 Total de valeurs de colonnes dupliquées : {columnValueDuplicates.Count}"
                );
            }
            if (fullRowDuplicates.Count > 0 || columnValueDuplicates.Count > 0)
            {
                detailsBuilder.AppendLine(new string('═', 60));
            }

            if (fullRowDuplicates.Count > 0)
            {
                detailsBuilder.AppendLine();
                detailsBuilder.AppendLine("🟠 LIGNES COMPLÈTES DUPLIQUÉES :");
                detailsBuilder.AppendLine();

                // Grouper les doublons par clé pour éviter les répétitions
                var groupedDuplicates = fullRowDuplicates
                    .GroupBy(d => d.RowKey)
                    .OrderBy(g => g.Min(d => d.RowIndex));

                foreach (var duplicateGroup in groupedDuplicates)
                {
                    var allRowIndices = duplicateGroup
                        .Select(d => d.RowIndex)
                        .OrderBy(idx => idx)
                        .ToList();

                    detailsBuilder.AppendLine(
                        $"📋 Groupe de lignes complètes dupliquées ({allRowIndices.Count} ligne(s)) :"
                    );
                    detailsBuilder.AppendLine(
                        $"   • Lignes concernées : {string.Join(", ", allRowIndices.Select(idx => idx + 1))}"
                    );
                    var firstDuplicate = duplicateGroup.First();
                    if (!string.IsNullOrEmpty(firstDuplicate.DuplicateInfo))
                    {
                        detailsBuilder.AppendLine($"   • Détails : {firstDuplicate.DuplicateInfo}");
                    }

                    detailsBuilder.AppendLine(new string('─', 60));
                }
            }

            if (columnValueDuplicates.Count > 0)
            {
                detailsBuilder.AppendLine();
                detailsBuilder.AppendLine("🩷 VALEURS DUPLIQUÉES DANS LES COLONNES :");
                detailsBuilder.AppendLine();

                // Grouper par colonne
                var groupedByColumnForDuplicates = columnValueDuplicates
                    .GroupBy(d => d.ColumnName)
                    .OrderBy(g => g.Key);

                foreach (var columnGroup in groupedByColumnForDuplicates)
                {
                    detailsBuilder.AppendLine($"📋 Colonne '{columnGroup.Key}' :");

                    // Grouper par valeur
                    var groupedByValue = columnGroup
                        .GroupBy(d => d.RowKey)
                        .OrderBy(g => g.Min(d => d.RowIndex));

                    foreach (var valueGroup in groupedByValue)
                    {
                        var allRowIndices = valueGroup
                            .Select(d => d.RowIndex)
                            .OrderBy(idx => idx)
                            .ToList();

                        var firstDuplicate = valueGroup.First();
                        detailsBuilder.AppendLine(
                            $"   • Valeur dupliquée aux lignes : {string.Join(", ", allRowIndices.Select(idx => idx + 1))}"
                        );
                        if (!string.IsNullOrEmpty(firstDuplicate.DuplicateInfo))
                        {
                            detailsBuilder.AppendLine($"     {firstDuplicate.DuplicateInfo}");
                        }
                    }

                    detailsBuilder.AppendLine(new string('─', 60));
                }
            }

            return detailsBuilder.ToString();
        }

        // Méthode pour nettoyer les données précédentes
        private void ClearPreviousData()
        {
            try
            {
                // 1. Vider la liste des cellules invalides
                _invalidCells.Clear();

                // 2. Vider la liste des lignes dupliquées
                _duplicateRows.Clear();

                // 3. Vider la grille
                gridControl1.DataSource = null;

                // 4. Forcer le redessinage pour effacer les couleurs précédentes
                gridView1.RefreshData();
                gridView1.Invalidate();

                // 5. Restaurer la taille du GridControl pour utiliser tout l'espace
                gridControl1.Dock = DockStyle.Fill;

                // 6. Masquer le TextBox des attributs
                xmlContentTextBox.Visible = false;

                // 7. Effacer les messages de debug (optionnel)
                System.Diagnostics.Debug.WriteLine("=== DONNÉES PRÉCÉDENTES NETTOYÉES ===");

                System.Diagnostics.Debug.WriteLine(
                    "✅ Nettoyage terminé - Prêt pour un nouveau fichier"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur lors du nettoyage: {ex.Message}");
            }
        }

        // Fonction principale pour exécuter la vérification
        // Retourne true si la vérification a réussi, false sinon
        // Surcharge avec connexion existante et nom de table temporaire (pour executerButton_Click)
        private bool ExecuteVerification(
            MySqlConnection existingConnection,
            out string tempTableName
        )
        {
            tempTableName = null;

            try
            {
                // Vérifier que le XML est chargé
                if (!XmlDataManager.HasXmlData)
                {
                    MessageBox.Show(
                        "Aucun fichier XML n'est disponible. Veuillez charger un fichier XML.",
                        "Erreur",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return false;
                }

                // Vérifier que des données sont disponibles
                if (_currentDataTable == null || _currentDataTable.Rows.Count == 0)
                {
                    MessageBox.Show(
                        "Aucune donnée disponible. Veuillez d'abord charger un fichier Excel.",
                        "Erreur",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return false;
                }

                // S'assurer que les dernières éditions sont validées
                gridView1.CloseEditor();
                gridView1.UpdateCurrentRow();

                // Vérifier que les données sont bien structurées avant de continuer
                if (_lastColumnsConfig != null && _lastColumnsConfig.Count > 0)
                {
                    // Revalider toutes les données pour s'assurer qu'il n'y a pas d'erreurs
                    _invalidCells.Clear();
                    _duplicateRows.Clear();
                    ValidateDataAndColorColumns(_currentDataTable, _lastColumnsConfig);

                    // Vérifier qu'il n'y a pas d'erreurs de validation ou de doublons
                    if (_invalidCells != null && _invalidCells.Count > 0)
                    {
                        MessageBox.Show(
                            "Il y a des erreurs dans les données chargées.\n\nVeuillez corriger les erreurs avant de passer à cette étape.",
                            "Erreurs de validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }

                    // Vérifier qu'il n'y a pas de lignes dupliquées
                    if (_duplicateRows != null && _duplicateRows.Count > 0)
                    {
                        MessageBox.Show(
                            $"Il y a {_duplicateRows.Count} ligne(s) dupliquée(s) dans les données chargées.\n\nVeuillez supprimer ou corriger les doublons avant de passer à cette étape.\n\nUtilisez le bouton 'Valider contraintes' pour voir les détails.",
                            "Lignes dupliquées détectées",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }
                }
                else
                {
                    // Si on n'a pas de configuration de colonnes, parser le XML pour obtenir les colonnes
                    string xmlContentForColumns = XmlDataManager.XmlContent;
                    if (string.IsNullOrEmpty(xmlContentForColumns))
                    {
                        MessageBox.Show(
                            "Le contenu XML est vide.",
                            "Erreur",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error
                        );
                        return false;
                    }

                    List<ColumnConfig> columns = ParseXmlColumns(xmlContentForColumns);
                    if (columns == null || columns.Count == 0)
                    {
                        MessageBox.Show(
                            "Impossible de parser les colonnes depuis le fichier XML.",
                            "Erreur",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error
                        );
                        return false;
                    }

                    // Valider les données avec les colonnes parsées
                    _invalidCells.Clear();
                    _duplicateRows.Clear();
                    ValidateDataAndColorColumns(_currentDataTable, columns);

                    // Vérifier qu'il n'y a pas d'erreurs de validation
                    if (_invalidCells != null && _invalidCells.Count > 0)
                    {
                        MessageBox.Show(
                            "Il y a des erreurs dans les données chargées.\n\nVeuillez corriger les erreurs avant de passer à cette étape.",
                            "Erreurs de validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }

                    // Vérifier qu'il n'y a pas de lignes dupliquées
                    if (_duplicateRows != null && _duplicateRows.Count > 0)
                    {
                        MessageBox.Show(
                            $"Il y a {_duplicateRows.Count} ligne(s) dupliquée(s) dans les données chargées.\n\nVeuillez supprimer ou corriger les doublons avant de passer à cette étape.\n\nUtilisez le bouton 'Valider contraintes' pour voir les détails.",
                            "Lignes dupliquées détectées",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }
                }

                // Extraire les requêtes de vérification depuis le XML
                string xmlContent = XmlDataManager.XmlContent;

                // Vérifier s'il y a des requêtes nommées
                List<NamedQuery> namedQueries = ExtractNamedQueriesFromXml(xmlContent);

                // Vérifier qu'il y a des requêtes nommées
                if (namedQueries == null || namedQueries.Count == 0)
                {
                    MessageBox.Show(
                        "Aucune requête de vérification trouvée dans le fichier XML.\n\nVeuillez ajouter des requêtes nommées <requete nom=\"...\"> dans la balise <scriptaverifier>.",
                        "Aucune requête de vérification",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    return false;
                }

                System.Diagnostics.Debug.WriteLine(
                    $"✅ {namedQueries.Count} requête(s) nommée(s) trouvée(s)"
                );

                // Utiliser la connexion existante
                MySqlConnection connection = existingConnection;

                // Toujours créer la table temporaire
                string tableName = "imported_data";
                // Déclarer columnsForTable ici pour qu'il soit accessible dans tous les blocs
                List<ColumnConfig> columnsForTable = null;

                // Utiliser la configuration des colonnes existante si disponible
                if (_lastColumnsConfig != null && _lastColumnsConfig.Count > 0)
                {
                    columnsForTable = _lastColumnsConfig;
                }
                else
                {
                    columnsForTable = ParseXmlColumns(xmlContent);
                    if (columnsForTable == null || columnsForTable.Count == 0)
                    {
                        MessageBox.Show(
                            "Impossible de parser les colonnes depuis le fichier XML.",
                            "Erreur",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error
                        );
                        return false;
                    }
                }

                // Utiliser le nom du fichier Excel (sans extension) comme nom de table temporaire
                if (
                    !string.IsNullOrWhiteSpace(_lastExcelFilePath)
                    && File.Exists(_lastExcelFilePath)
                )
                {
                    string excelFileName = Path.GetFileNameWithoutExtension(_lastExcelFilePath);
                    if (!string.IsNullOrWhiteSpace(excelFileName))
                    {
                        tableName = CleanTableName(excelFileName);
                    }
                }

                ShowBusy(
                    "Veuillez patienter",
                    "Création de la table temporaire pour la vérification..."
                );

                try
                {
                    // Créer la table temporaire et insérer les données dans la MÊME connexion
                    int rowsInserted = CreateTableAndInsertData(
                        tableName,
                        columnsForTable,
                        _currentDataTable,
                        null, // Pas de script SQL à exécuter ici
                        connection // Passer la connexion actuelle
                    );
                }
                catch (Exception ex)
                {
                    HideBusy();
                    MessageBox.Show(
                        $"Erreur lors de la création de la table temporaire pour la vérification:\n\n{ex.Message}",
                        "Erreur",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return false;
                }

                HideBusy();

                // Remplacer {temp_table} dans les scripts (insensible à la casse)
                string replacementValue = $"`{tableName}`";

                // Remplacer dans toutes les requêtes nommées
                foreach (var query in namedQueries)
                {
                    query.Script = query.Script.Replace("{temp_table}", replacementValue);
                    query.Script = query.Script.Replace("{TEMP_TABLE}", replacementValue);
                    query.Script = query.Script.Replace("{Temp_Table}", replacementValue);
                    query.Script = query.Script.Replace("{TEMP_table}", replacementValue);
                    query.Script = query.Script.Replace("{temp_TABLE}", replacementValue);
                }

                // Retourner le nom de la table temporaire
                tempTableName = tableName;

                // Exécuter les requêtes de vérification
                {
                    // Exécuter chaque requête nommée séparément
                    List<string> allResults = new List<string>();
                    bool allPassed = true;

                    foreach (var namedQuery in namedQueries)
                    {
                        string currentScript = namedQuery.Script;

                        using (MySqlCommand cmd = new MySqlCommand(currentScript, connection))
                        {
                            try
                            {
                                if (
                                    currentScript
                                        .TrimStart()
                                        .StartsWith("SELECT", StringComparison.OrdinalIgnoreCase)
                                )
                                {
                                    using (MySqlDataReader reader = cmd.ExecuteReader())
                                    {
                                        List<string> resultLines = new List<string>();
                                        List<string> columnNames = new List<string>();

                                        for (int i = 0; i < reader.FieldCount; i++)
                                        {
                                            columnNames.Add(reader.GetName(i));
                                        }

                                        object firstValue = null;
                                        bool isFirstRow = true;

                                        while (reader.Read())
                                        {
                                            List<string> rowValues = new List<string>();
                                            for (int i = 0; i < reader.FieldCount; i++)
                                            {
                                                object value = reader.IsDBNull(i)
                                                    ? "NULL"
                                                    : reader.GetValue(i);
                                                rowValues.Add($"{columnNames[i]}={value}");
                                                if (isFirstRow && i == 0)
                                                {
                                                    firstValue = value;
                                                }
                                            }
                                            resultLines.Add(string.Join(" | ", rowValues));
                                            isFirstRow = false;
                                        }

                                        string queryResultStr = string.Join("\n", resultLines);

                                        // Interpréter le résultat booléen :
                                        // - Si la requête retourne des lignes (erreurs trouvées) → vérification ÉCHOUÉE (queryPassed = false)
                                        // - Si la requête retourne 0 lignes (pas d'erreurs) → vérification PASSÉE (queryPassed = true)
                                        bool queryPassed = resultLines.Count == 0;

                                        allPassed = allPassed && queryPassed;

                                        // Afficher les détails seulement si la vérification a échoué
                                        if (!queryPassed)
                                        {
                                            // Construire le message de résultat
                                            string resultMessage =
                                                $"📋 Requête: {namedQuery.Name}\n"
                                                + $"Résultat: {(queryPassed ? "✅ PASSÉ" : "❌ ÉCHOUÉ")}\n";
                                            resultMessage +=
                                                $"Lignes: {resultLines.Count}\n"
                                                + $"Valeurs:\n{queryResultStr}\n";
                                            allResults.Add(resultMessage);
                                        }
                                    }
                                }
                                else
                                {
                                    int rowsAffected = cmd.ExecuteNonQuery();
                                    allResults.Add(
                                        $"📋 Requête: {namedQuery.Name}\n"
                                            + $"✅ Exécutée avec succès ({rowsAffected} ligne(s) affectée(s))\n"
                                    );
                                }
                            }
                            catch (Exception ex)
                            {
                                allPassed = false;
                                allResults.Add(
                                    $"📋 Requête: {namedQuery.Name}\n" + $"❌ ERREUR: {ex.Message}\n"
                                );
                            }
                        }
                    }

                    // Afficher les résultats selon le résultat global
                    if (allPassed)
                    {
                        // Si toutes les vérifications ont réussi, afficher un MessageBox simple
                        MessageBox.Show(
                            $"✅ Toutes les vérifications ont réussi !\n\n{namedQueries.Count} requête(s) vérifiée(s) avec succès.",
                            "✅ Vérification réussie",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information
                        );
                    }
                    else
                    {
                        // Si certaines vérifications ont échoué, afficher les détails
                        string finalMessage =
                            $"📊 Résultats de la vérification ({namedQueries.Count} requête(s)):\n\n";
                        finalMessage += string.Join("\n---\n\n", allResults);
                        finalMessage +=
                            $"\n\nRésultat global: ❌ CERTAINES VÉRIFICATIONS ONT ÉCHOUÉ";

                        // Utiliser ShowScrollablePopup pour afficher les résultats (peut être long)
                        ShowScrollablePopup("❌ Vérification échouée", finalMessage);
                    }

                    return allPassed;
                }
            }
            catch (MySqlException ex)
            {
                HideBusy();
                MessageBox.Show(
                    $"Erreur MySQL lors de la vérification:\n\n{ex.Message}\n\nCode d'erreur: {ex.Number}",
                    "Erreur MySQL",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
            catch (Exception ex)
            {
                HideBusy();
                MessageBox.Show(
                    $"Erreur lors de la vérification:\n\n{ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
        }

        // Fonction principale pour exécuter la vérification (surcharge sans paramètres)
        // Retourne true si la vérification a réussi, false sinon
        private bool ExecuteVerification()
        {
            // Vérifier la connexion à la base de données
            ShowBusy("Vérification en cours...", "Connexion à la base de données...");

            if (!TestDatabaseConnection())
            {
                HideBusy();
                var config = Program.Config;
                MessageBox.Show(
                    $"Impossible de se connecter à la base de données.\n\nVeuillez vérifier:\n- Que le serveur MySQL est démarré\n- Les paramètres de connexion (server: {config.ServerName}, user: {config.MySqlUsername}, database: {config.DatabaseName})",
                    "Erreur de connexion",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }

            HideBusy();

            // Créer une nouvelle connexion pour cette vérification
            string connectionString = GetMySqlConnectionString();
            using (MySqlConnection connection = new MySqlConnection(connectionString))
            {
                connection.Open();
                string tempTableName;
                return ExecuteVerification(connection, out tempTableName);
            }
        }

        private void verifButton_Click(object sender, EventArgs e)
        {
            // Appeler la fonction de vérification
            ExecuteVerification();
        }

        private void executerButton_Click(object sender, EventArgs e)
        {
            try
            {
                // Vérifier la connexion à la base de données
                ShowBusy("Vérification en cours...", "Connexion à la base de données...");

                if (!TestDatabaseConnection())
                {
                    HideBusy();
                    var config = Program.Config;
                    MessageBox.Show(
                        $"Impossible de se connecter à la base de données.\n\nVeuillez vérifier:\n- Que le serveur MySQL est démarré\n- Les paramètres de connexion (server: {config.ServerName}, user: {config.MySqlUsername}, database: {config.DatabaseName})",
                        "Erreur de connexion",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return;
                }

                HideBusy();

                // Exécuter la vérification avec une connexion persistante
                string connectionString = GetMySqlConnectionString();
                string tempTableName = null;

                using (MySqlConnection connection = new MySqlConnection(connectionString))
                {
                    connection.Open();

                    // Exécuter la vérification avec la connexion existante
                    bool verificationResult = ExecuteVerification(connection, out tempTableName);

                    if (!verificationResult)
                    {
                        // La vérification a échoué, arrêter ici
                        return;
                    }

                    // La vérification a réussi, continuer avec l'exécution du script
                    string xmlContent = XmlDataManager.XmlContent;
                    string tableName = tempTableName ?? "imported_data";
                    List<ColumnConfig> columnsForTable = null;

                    // Déterminer si on a besoin de la table temporaire pour le script d'exécution
                    string executeScript = ExtractScriptFromXml(xmlContent);
                    bool needsTempTableForExecution =
                        !string.IsNullOrWhiteSpace(executeScript)
                        && executeScript.IndexOf("{temp_table}", StringComparison.OrdinalIgnoreCase)
                            >= 0;

                    // Si la table temporaire n'a pas été créée lors de la vérification, la créer maintenant
                    if (needsTempTableForExecution && string.IsNullOrEmpty(tempTableName))
                    {
                        // Créer la table temporaire avant d'exécuter le script d'exécution
                        ShowBusy(
                            "Veuillez patienter",
                            "Création de la table temporaire et insertion des données..."
                        );

                        // Utiliser la configuration des colonnes existante si disponible
                        if (_lastColumnsConfig != null && _lastColumnsConfig.Count > 0)
                        {
                            columnsForTable = _lastColumnsConfig;
                        }
                        else
                        {
                            columnsForTable = ParseXmlColumns(xmlContent);
                            if (columnsForTable == null || columnsForTable.Count == 0)
                            {
                                HideBusy();
                                MessageBox.Show(
                                    "Impossible de parser les colonnes depuis le fichier XML.",
                                    "Erreur",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error
                                );
                                return;
                            }
                        }

                        // Utiliser le nom du fichier Excel (sans extension) comme nom de table temporaire
                        tableName = "imported_data";
                        if (
                            !string.IsNullOrWhiteSpace(_lastExcelFilePath)
                            && File.Exists(_lastExcelFilePath)
                        )
                        {
                            string excelFileName = Path.GetFileNameWithoutExtension(
                                _lastExcelFilePath
                            );
                            if (!string.IsNullOrWhiteSpace(excelFileName))
                            {
                                tableName = CleanTableName(excelFileName);
                            }
                        }

                        try
                        {
                            // Créer la table temporaire et insérer les données dans la MÊME connexion
                            int rowsInserted = CreateTableAndInsertData(
                                tableName,
                                columnsForTable,
                                _currentDataTable,
                                null, // Pas de script SQL à exécuter ici, on le fera après
                                connection // Passer la connexion actuelle
                            );
                        }
                        catch (Exception ex)
                        {
                            HideBusy();
                            MessageBox.Show(
                                $"Erreur lors de la création de la table temporaire ou de l'insertion des données:\n\n{ex.Message}",
                                "Erreur",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error
                            );
                            return;
                        }

                        HideBusy();
                    }

                    // Exécuter le script d'exécution
                    if (!string.IsNullOrWhiteSpace(executeScript))
                    {
                        // Remplacer {temp_table} par le nom de la table temporaire si nécessaire
                        string finalScript = executeScript;

                        // Log pour debug : afficher le nom de la table temporaire créée
                        System.Diagnostics.Debug.WriteLine($"=== DEBUG REMPLACEMENT ===");
                        System.Diagnostics.Debug.WriteLine($"Table temporaire créée: {tableName}");
                        System.Diagnostics.Debug.WriteLine(
                            $"Script complet avant remplacement:\n{executeScript}"
                        );

                        // Remplacer {temp_table} par le nom de la table temporaire
                        // Vérifier si le script contient le placeholder (insensible à la casse)
                        bool placeholderFound = false;
                        if (
                            finalScript.IndexOf("{temp_table}", StringComparison.OrdinalIgnoreCase)
                            >= 0
                        )
                        {
                            placeholderFound = true;

                            // S'assurer que columnsForTable est initialisé
                            if (columnsForTable == null)
                            {
                                // Utiliser la configuration des colonnes existante si disponible
                                if (_lastColumnsConfig != null && _lastColumnsConfig.Count > 0)
                                {
                                    columnsForTable = _lastColumnsConfig;
                                }
                                else
                                {
                                    columnsForTable = ParseXmlColumns(xmlContent);
                                    if (columnsForTable == null || columnsForTable.Count == 0)
                                    {
                                        HideBusy();
                                        MessageBox.Show(
                                            "Impossible de parser les colonnes depuis le fichier XML.",
                                            "Erreur",
                                            MessageBoxButtons.OK,
                                            MessageBoxIcon.Error
                                        );
                                        return;
                                    }
                                }
                            }

                            // Construire la liste des colonnes sans l'id pour remplacer SELECT *
                            List<string> tempTableColumnsWithoutId = new List<string>();
                            foreach (ColumnConfig col in columnsForTable)
                            {
                                string columnName = CleanTableName(col.Name);
                                tempTableColumnsWithoutId.Add($"`{columnName}`");
                            }
                            string columnsList = string.Join(", ", tempTableColumnsWithoutId);

                            // Remplacer SELECT * FROM {temp_table} par la liste explicite de colonnes (sans id)
                            var selectStarPattern = new System.Text.RegularExpressions.Regex(
                                @"SELECT\s+\*\s+FROM\s+\{temp_table\}",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase
                                    | System.Text.RegularExpressions.RegexOptions.Singleline
                            );

                            if (selectStarPattern.IsMatch(finalScript))
                            {
                                finalScript = selectStarPattern.Replace(
                                    finalScript,
                                    $"SELECT {columnsList} FROM `{tableName}`"
                                );
                                System.Diagnostics.Debug.WriteLine(
                                    $"✅ SELECT * remplacé par liste de colonnes: {columnsList}"
                                );
                            }
                            else
                            {
                                // Essayer une variante plus flexible avec retours à la ligne et espaces
                                var flexiblePattern = new System.Text.RegularExpressions.Regex(
                                    @"SELECT\s*\*\s*FROM\s*\{temp_table\}",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase
                                        | System.Text.RegularExpressions.RegexOptions.Singleline
                                );

                                if (flexiblePattern.IsMatch(finalScript))
                                {
                                    finalScript = flexiblePattern.Replace(
                                        finalScript,
                                        $"SELECT {columnsList} FROM `{tableName}`"
                                    );
                                    System.Diagnostics.Debug.WriteLine(
                                        $"✅ SELECT * remplacé par liste de colonnes (flexible): {columnsList}"
                                    );
                                }
                                else
                                {
                                    // Remplacer simplement {temp_table} par le nom de la table
                                    finalScript = finalScript.Replace(
                                        "{temp_table}",
                                        $"`{tableName}`"
                                    );
                                    finalScript = finalScript.Replace(
                                        "{TEMP_TABLE}",
                                        $"`{tableName}`"
                                    );
                                    finalScript = finalScript.Replace(
                                        "{Temp_Table}",
                                        $"`{tableName}`"
                                    );
                                }
                            }

                            // Vérifier à nouveau après le premier remplacement si SELECT * est toujours présent
                            var selectStarWithRealTable = new System.Text.RegularExpressions.Regex(
                                @"SELECT\s*\*\s*FROM\s*`?"
                                    + System.Text.RegularExpressions.Regex.Escape(tableName)
                                    + @"`?",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase
                                    | System.Text.RegularExpressions.RegexOptions.Singleline
                            );

                            if (selectStarWithRealTable.IsMatch(finalScript))
                            {
                                finalScript = selectStarWithRealTable.Replace(
                                    finalScript,
                                    $"SELECT {columnsList} FROM `{tableName}`"
                                );
                                System.Diagnostics.Debug.WriteLine(
                                    $"✅ SELECT * remplacé par liste de colonnes (après remplacement): {columnsList}"
                                );
                            }

                            // Si la requête est INSERT INTO ... SELECT, ajouter la liste des colonnes de destination
                            // pour éviter l'erreur "Column count doesn't match"
                            var insertIntoSelectPattern = new System.Text.RegularExpressions.Regex(
                                @"INSERT\s+INTO\s+([^\s\(]+)\s+SELECT",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase
                                    | System.Text.RegularExpressions.RegexOptions.Singleline
                            );

                            if (insertIntoSelectPattern.IsMatch(finalScript))
                            {
                                var match = insertIntoSelectPattern.Match(finalScript);
                                string tableNameDest = match.Groups[1].Value.Trim('`');

                                // Vérifier si les colonnes de destination ne sont pas déjà spécifiées
                                if (!finalScript.Contains($"INSERT INTO {match.Groups[1].Value} ("))
                                {
                                    // Ajouter la liste des colonnes de destination dans la clause INSERT
                                    finalScript = insertIntoSelectPattern.Replace(
                                        finalScript,
                                        $"INSERT INTO {match.Groups[1].Value} ({columnsList}) SELECT",
                                        1
                                    );
                                    System.Diagnostics.Debug.WriteLine(
                                        $"✅ Colonnes de destination ajoutées dans INSERT INTO: ({columnsList})"
                                    );
                                }
                            }

                            System.Diagnostics.Debug.WriteLine(
                                $"✅ Remplacement effectué: {{temp_table}} -> {tableName}"
                            );
                        }
                        else
                        {
                            // Vérifier si le script contient une requête INSERT
                            // Si c'est une insertion, elle DOIT contenir {temp_table} pour référencer la table temporaire
                            bool isInsertQuery = System.Text.RegularExpressions.Regex.IsMatch(
                                executeScript,
                                @"\bINSERT\s+INTO\b",
                                System.Text.RegularExpressions.RegexOptions.IgnoreCase
                            );

                            if (isInsertQuery)
                            {
                                // C'est une requête INSERT, elle DOIT contenir {temp_table}
                                System.Diagnostics.Debug.WriteLine(
                                    "⚠️ ATTENTION: Le script est une requête INSERT mais ne contient pas le placeholder {temp_table}"
                                );
                                System.Diagnostics.Debug.WriteLine(
                                    $"Le script contient: {executeScript}"
                                );

                                // Afficher un message d'erreur et arrêter l'exécution
                                MessageBox.Show(
                                    $"❌ ERREUR: Le script d'exécution est une requête INSERT mais ne contient pas le placeholder {{temp_table}}.\n\n"
                                        + $"Le nom de la table temporaire créée est: {tableName}\n\n"
                                        + $"Les requêtes INSERT doivent utiliser {{temp_table}} pour référencer la table temporaire.\n\n"
                                        + $"Script actuel:\n{executeScript.Substring(0, Math.Min(500, executeScript.Length))}...",
                                    "Erreur de configuration",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error
                                );
                                return;
                            }
                            else
                            {
                                // Ce n'est pas une requête INSERT (UPDATE, ALTER TABLE, etc.), on peut continuer sans {temp_table}
                                System.Diagnostics.Debug.WriteLine(
                                    "ℹ️ INFO: Le script n'est pas une requête INSERT, le placeholder {temp_table} n'est pas requis."
                                );
                            }
                        }

                        System.Diagnostics.Debug.WriteLine(
                            $"Script complet après remplacement:\n{finalScript}"
                        );
                        System.Diagnostics.Debug.WriteLine($"=== FIN DEBUG ===");

                        // Exécuter toutes les requêtes SQL du script (séparées par des point-virgules)
                        string[] statements = finalScript.Split(
                            new[] { ';' },
                            StringSplitOptions.RemoveEmptyEntries
                        );

                        int totalRowsAffected = 0;
                        int statementsExecuted = 0;

                        foreach (string statement in statements)
                        {
                            string trimmedStatement = statement.Trim();
                            if (!string.IsNullOrWhiteSpace(trimmedStatement))
                            {
                                try
                                {
                                    using (
                                        MySqlCommand execCmd = new MySqlCommand(
                                            trimmedStatement,
                                            connection
                                        )
                                    )
                                    {
                                        int rowsAffected = execCmd.ExecuteNonQuery();
                                        totalRowsAffected += rowsAffected;
                                        statementsExecuted++;

                                        System.Diagnostics.Debug.WriteLine(
                                            $"Requête exécutée: {trimmedStatement.Substring(0, Math.Min(50, trimmedStatement.Length))}... - {rowsAffected} ligne(s) affectée(s)"
                                        );
                                    }
                                }
                                catch (MySqlException ex)
                                {
                                    // Ignorer l'erreur si la colonne existe déjà (erreur 1060) pour ALTER TABLE
                                    if (
                                        ex.Number == 1060
                                        && trimmedStatement.ToUpper().Contains("ALTER TABLE")
                                    )
                                    {
                                        System.Diagnostics.Debug.WriteLine(
                                            $"Colonne déjà existante, ignorée: {ex.Message}"
                                        );
                                        statementsExecuted++;
                                        continue;
                                    }
                                    // Pour les autres erreurs, relancer l'exception
                                    throw new Exception(
                                        $"Erreur lors de l'exécution de la requête:\n{trimmedStatement}\n\n{ex.Message}",
                                        ex
                                    );
                                }
                            }
                        }

                        // Afficher le résultat de l'exécution
                        HideBusy();
                        MessageBox.Show(
                            $"✅ Vérification réussie !\n\n✅ Script d'exécution exécuté avec succès !\n\n📊 {statementsExecuted} requête(s) exécutée(s).\n📈 {totalRowsAffected} ligne(s) affectée(s) au total.",
                            "Exécution réussie",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information
                        );
                        // Retourner vers Form1 après exécution réussie
                        ReturnToForm1(fromExecution: true);
                        return;
                    }
                    else
                    {
                        // Afficher seulement le résultat de la vérification
                        HideBusy();
                        MessageBox.Show(
                            $"✅ Vérification réussie !\n\nAucun script d'exécution trouvé dans la balise <scriptaexecuter>.",
                            "Vérification réussie",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information
                        );
                    }
                }
            }
            catch (MySqlException ex)
            {
                HideBusy();
                MessageBox.Show(
                    $"Erreur MySQL lors de l'exécution:\n\n{ex.Message}\n\nCode d'erreur: {ex.Number}",
                    "Erreur MySQL",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
            catch (Exception ex)
            {
                HideBusy();
                MessageBox.Show(
                    $"Erreur lors de l'exécution:\n\n{ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Parser le XML pour extraire les colonnes
        private List<ColumnConfig> ParseXmlColumns(string xmlContent)
        {
            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                List<ColumnConfig> columns = new List<ColumnConfig>();
                XmlNodeList columnNodes = xmlDoc.SelectNodes("//colonne");

                foreach (XmlNode columnNode in columnNodes)
                {
                    ColumnConfig col = new ColumnConfig
                    {
                        Name = columnNode.Attributes["nom"]?.Value ?? "",
                        Type = columnNode.Attributes["type"]?.Value ?? "string",
                        Nullable = columnNode.Attributes["nullable"]?.Value ?? "null",
                        ExcelColumnName = columnNode.Attributes["colonneExcel"]?.Value ?? "", // Mapping par nom de colonne Excel
                        // Par défaut, si checkDuplication n'est pas défini, on ne vérifie pas les doublons
                        CheckDuplication =
                            columnNode.Attributes["checkDuplication"] == null
                                ? false
                                : (
                                    columnNode.Attributes["checkDuplication"].Value.ToLower()
                                        == "true"
                                    || columnNode.Attributes["checkDuplication"].Value == "1"
                                ),
                    };

                    if (
                        columnNode.Attributes["maxlength"] != null
                        && int.TryParse(columnNode.Attributes["maxlength"].Value, out int maxLength)
                    )
                    {
                        col.MaxLength = maxLength;
                    }

                    columns.Add(col);
                }

                return columns;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur lors du parsing XML: {ex.Message}");
                return null;
            }
        }

        // Extraire le script SQL à exécuter depuis le XML
        private string ExtractScriptFromXml(string xmlContent)
        {
            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Chercher directement la balise scriptaexecuter (nouvelle structure)
                XmlNode scriptNode = xmlDoc.SelectSingleNode("//scriptaexecuter");

                if (scriptNode != null && !string.IsNullOrWhiteSpace(scriptNode.InnerText))
                {
                    return scriptNode.InnerText.Trim();
                }

                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'extraction du script: {ex.Message}"
                );
                return null;
            }
        }

        // Extraire le script SQL UPDATE à exécuter depuis le XML
        private string ExtractUpdateScriptFromXml(string xmlContent)
        {
            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Chercher la balise scriptaexecuter > update
                XmlNode updateNode = xmlDoc.SelectSingleNode("//scriptaexecuter/update");

                if (updateNode != null && !string.IsNullOrWhiteSpace(updateNode.InnerText))
                {
                    return updateNode.InnerText.Trim();
                }

                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'extraction du script UPDATE: {ex.Message}"
                );
                return null;
            }
        }

        // Extraire le script SQL UPDATE2 à exécuter depuis le XML
        private string ExtractUpdate2ScriptFromXml(string xmlContent)
        {
            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Chercher la balise scriptaexecuter > update2
                XmlNode update2Node = xmlDoc.SelectSingleNode("//scriptaexecuter/update2");

                if (update2Node != null && !string.IsNullOrWhiteSpace(update2Node.InnerText))
                {
                    return update2Node.InnerText.Trim();
                }

                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'extraction du script UPDATE2: {ex.Message}"
                );
                return null;
            }
        }

        // Classe pour stocker une requête nommée
        public class NamedQuery
        {
            public string Name { get; set; }
            public string Script { get; set; }
        }

        // Extraire toutes les requêtes nommées depuis le XML
        private List<NamedQuery> ExtractNamedQueriesFromXml(string xmlContent)
        {
            List<NamedQuery> queries = new List<NamedQuery>();

            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Chercher toutes les balises <requete nom="..."> dans scriptaverifier
                XmlNodeList queryNodes = xmlDoc.SelectNodes("//scriptaverifier/requete");

                if (queryNodes != null && queryNodes.Count > 0)
                {
                    foreach (XmlNode queryNode in queryNodes)
                    {
                        string queryName = queryNode.Attributes["nom"]?.Value;
                        string queryScript = queryNode.InnerText?.Trim();

                        if (
                            !string.IsNullOrWhiteSpace(queryName)
                            && !string.IsNullOrWhiteSpace(queryScript)
                        )
                        {
                            // Décoder les entités HTML
                            queryScript = System.Net.WebUtility.HtmlDecode(queryScript);

                            queries.Add(new NamedQuery { Name = queryName, Script = queryScript });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'extraction des requêtes nommées: {ex.Message}"
                );
            }

            return queries;
        }

        // Extraire le script SQL de vérification depuis le XML (compatible avec l'ancien format)
        private string ExtractVerifierScriptFromXml(string xmlContent)
        {
            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Chercher la balise scriptaverifier
                XmlNode verifierNode = xmlDoc.SelectSingleNode("//scriptaverifier");

                if (verifierNode != null)
                {
                    // Vérifier d'abord s'il y a des requêtes nommées
                    XmlNodeList namedQueries = verifierNode.SelectNodes("requete");

                    if (namedQueries != null && namedQueries.Count > 0)
                    {
                        // Si des requêtes nommées existent, retourner null pour indiquer qu'on doit les traiter séparément
                        return null;
                    }

                    // Sinon, utiliser le texte direct (ancien format)
                    if (!string.IsNullOrWhiteSpace(verifierNode.InnerText))
                    {
                        string script = verifierNode.InnerText.Trim();
                        // Décoder explicitement les entités HTML au cas où
                        script = System.Net.WebUtility.HtmlDecode(script);
                        return script;
                    }
                }

                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'extraction du script de vérification: {ex.Message}"
                );
                return null;
            }
        }

        // Nettoyer le nom de la table (supprimer les caractères non valides pour MySQL)
        private string CleanTableName(string tableName)
        {
            // Remplacer les espaces par des underscores
            tableName = tableName.Replace(" ", "_");

            // Supprimer les caractères non alphanumériques sauf underscore
            StringBuilder cleaned = new StringBuilder();
            foreach (char c in tableName)
            {
                if (char.IsLetterOrDigit(c) || c == '_')
                {
                    cleaned.Append(c);
                }
            }

            // Vérifier que le nom ne commence pas par un chiffre
            if (cleaned.Length > 0 && char.IsDigit(cleaned[0]))
            {
                cleaned.Insert(0, "t_");
            }

            // Vérifier que le nom n'est pas vide
            if (cleaned.Length == 0)
            {
                cleaned.Append("imported_data");
            }

            return cleaned.ToString();
        }

        // Convertir un type XML en type MySQL
        private string ConvertXmlTypeToMySqlType(ColumnConfig column)
        {
            string mysqlType = "";

            switch (column.Type.ToLower())
            {
                case "string":
                case "str":
                    if (column.MaxLength.HasValue && column.MaxLength.Value > 0)
                    {
                        mysqlType = $"VARCHAR({column.MaxLength.Value})";
                    }
                    else
                    {
                        mysqlType = "TEXT";
                    }
                    break;

                case "number":
                case "int":
                case "integer":
                    mysqlType = "INT";
                    break;

                case "double":
                    mysqlType = "DOUBLE";
                    break;

                case "decimal":
                    mysqlType = "DECIMAL(10,2)";
                    break;

                case "date":
                case "datetime":
                    mysqlType = "DATE";
                    break;

                case "bool":
                case "boolean":
                    mysqlType = "BOOLEAN";
                    break;

                default:
                    mysqlType = "TEXT";
                    break;
            }

            return mysqlType;
        }

        // Obtenir la chaîne de connexion MySQL
        private string GetMySqlConnectionString()
        {
            // Utiliser la configuration chargée depuis Program.Config
            var config = Program.Config;

            // Construire la chaîne de connexion avec les valeurs de configuration
            return $"Server={config.ServerName};Database={config.DatabaseName};Uid={config.MySqlUsername};Pwd={config.MySqlPassword};";
        }

        // Tester la connexion à la base de données
        private bool TestDatabaseConnection()
        {
            try
            {
                string connectionString = GetMySqlConnectionString();

                using (MySqlConnection connection = new MySqlConnection(connectionString))
                {
                    connection.Open();

                    // Vérifier que la connexion est vraiment ouverte
                    if (connection.State == System.Data.ConnectionState.Open)
                    {
                        // Tester une requête simple pour vérifier que la base existe et est accessible
                        using (MySqlCommand cmd = new MySqlCommand("SELECT 1", connection))
                        {
                            cmd.ExecuteScalar();
                        }

                        return true;
                    }

                    return false;
                }
            }
            catch (MySqlException ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur MySQL lors du test de connexion: {ex.Message}"
                );
                throw; // Relancer l'exception pour être capturée par le try-catch
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors du test de connexion: {ex.Message}"
                );
                throw; // Relancer l'exception pour être capturée par le try-catch
            }
        }

        // Créer la table SQL et insérer les données
        private int CreateTableAndInsertData(
            string tableName,
            List<ColumnConfig> columns,
            DataTable dataTable,
            string scriptSql = null,
            MySqlConnection existingConnection = null
        )
        {
            bool shouldCloseConnection = false;
            MySqlConnection connection = existingConnection;

            if (connection == null)
            {
                string connectionString = GetMySqlConnectionString();
                connection = new MySqlConnection(connectionString);
                connection.Open();
                shouldCloseConnection = true;
            }

            try
            {
                // 1. Créer la table temporaire avec le nom du fichier Excel (sans préfixe temp_)
                // Note: La table temporaire n'est pas supprimée automatiquement, elle sera conservée
                string tempTableName = tableName;

                // Supprimer la table temporaire si elle existe déjà
                using (
                    MySqlCommand dropCmd = new MySqlCommand(
                        $"DROP TEMPORARY TABLE IF EXISTS `{tempTableName}`",
                        connection
                    )
                )
                {
                    dropCmd.ExecuteNonQuery();
                }

                StringBuilder createTableSql = new StringBuilder();
                createTableSql.Append($"CREATE TEMPORARY TABLE `{tempTableName}` (");
                createTableSql.Append("`id` INT AUTO_INCREMENT PRIMARY KEY, ");

                for (int i = 0; i < columns.Count; i++)
                {
                    ColumnConfig col = columns[i];
                    string columnName = CleanTableName(col.Name);
                    string mysqlType = ConvertXmlTypeToMySqlType(col);
                    string nullable = col.Nullable.ToLower() == "not null" ? "NOT NULL" : "NULL";

                    createTableSql.Append($"`{columnName}` {mysqlType} {nullable}");

                    if (i < columns.Count - 1)
                    {
                        createTableSql.Append(", ");
                    }
                }

                createTableSql.Append(
                    ") ENGINE=InnoDB AUTO_INCREMENT=1 DEFAULT CHARSET=utf8 ROW_FORMAT=DYNAMIC;"
                );

                using (
                    MySqlCommand createCmd = new MySqlCommand(createTableSql.ToString(), connection)
                )
                {
                    createCmd.ExecuteNonQuery();
                }

                // Afficher le message de création de la table temporaire directement après la création
                /*MessageBox.Show(
                    $"✅ Table temporaire '{tempTableName}' créée avec succès !",
                    "Table temporaire créée",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );*/

                // 3. Insérer les données dans la table temporaire d'abord
                int tempRowsInserted = 0;
                foreach (DataRow row in dataTable.Rows)
                {
                    StringBuilder insertSql = new StringBuilder();
                    insertSql.Append($"INSERT INTO `{tempTableName}` (");

                    List<string> columnNames = new List<string>();
                    List<string> values = new List<string>();

                    // S'assurer qu'on traite toutes les colonnes XML définies
                    for (int i = 0; i < columns.Count; i++)
                    {
                        ColumnConfig col = columns[i];
                        string columnName = CleanTableName(col.Name);
                        columnNames.Add($"`{columnName}`");

                        // S'assurer que l'index est valide pour le DataRow
                        object value = null;
                        if (i < row.ItemArray.Length)
                        {
                            value = row[i];
                        }
                        else
                        {
                            // Si l'index est hors limites, utiliser DBNull
                            value = DBNull.Value;
                        }

                        if (
                            value == null
                            || value == DBNull.Value
                            || (value is string && string.IsNullOrWhiteSpace(value.ToString()))
                        )
                        {
                            values.Add("NULL");
                        }
                        else
                        {
                            string mysqlValue = EscapeMySqlValue(value, col.Type);
                            values.Add(mysqlValue);
                        }
                    }

                    // Vérifier que le nombre de colonnes correspond au nombre de valeurs
                    if (columnNames.Count != values.Count)
                    {
                        throw new InvalidOperationException(
                            $"Erreur de mapping: nombre de colonnes ({columnNames.Count}) ne correspond pas au nombre de valeurs ({values.Count}) pour la ligne."
                        );
                    }

                    insertSql.Append(string.Join(", ", columnNames));
                    insertSql.Append(") VALUES (");
                    insertSql.Append(string.Join(", ", values));
                    insertSql.Append(");");

                    using (
                        MySqlCommand insertCmd = new MySqlCommand(insertSql.ToString(), connection)
                    )
                    {
                        tempRowsInserted += insertCmd.ExecuteNonQuery();
                    }
                }

                // Vérifier que les données sont bien dans la table temporaire
                int actualRowCount = 0;
                using (
                    MySqlCommand countCmd = new MySqlCommand(
                        $"SELECT COUNT(*) FROM `{tempTableName}`",
                        connection
                    )
                )
                {
                    actualRowCount = Convert.ToInt32(countCmd.ExecuteScalar());
                }

                // Le contenu de la table temporaire sera affiché avant l'exécution du script de vérification

                // Note: La table temporaire existe uniquement pendant cette session de connexion
                // Si vous fermez la connexion, la table temporaire disparaîtra
                // Pour tester les données, utilisez: SELECT * FROM `{tempTableName}` dans la même connexion

                // 4. Exécuter le script SQL si fourni (la table temporaire sera utilisée via {temp_table})
                int rowsInserted = 0;

                // Si un script SQL est fourni dans le XML, l'utiliser
                if (!string.IsNullOrWhiteSpace(scriptSql))
                {
                    // Utiliser le nom du fichier Excel comme nom de table de destination (pour le placeholder {table_name})
                    string destinationTableNameForQuery = CleanTableName(tableName);

                    // Le script SQL peut utiliser {table_name} pour sa propre table de destination
                    // et {temp_table} pour faire référence à la table temporaire
                    string finalScript = scriptSql;

                    // Convertir la requête INSERT avec VALUES en INSERT ... SELECT depuis la table temporaire
                    // Si la requête contient "VALUES (@", on la transforme en INSERT ... SELECT
                    if (finalScript.Contains("VALUES (@"))
                    {
                        // Extraire les colonnes de la clause INSERT
                        int insertStart = finalScript.IndexOf("INSERT INTO");
                        int valuesStart = finalScript.IndexOf("VALUES");

                        if (insertStart >= 0 && valuesStart > insertStart)
                        {
                            // Extraire la partie INSERT INTO ... (colonnes)
                            string insertPart = finalScript.Substring(
                                insertStart,
                                valuesStart - insertStart
                            );

                            // Construire la liste des colonnes de la table temporaire
                            List<string> tempTableColumns = new List<string>();
                            foreach (ColumnConfig col in columns)
                            {
                                string columnName = CleanTableName(col.Name);
                                tempTableColumns.Add($"`{columnName}`");
                            }

                            // Créer la requête INSERT ... SELECT depuis la table temporaire
                            // Utiliser {temp_table} comme placeholder qui sera remplacé par le nom de la table temporaire
                            string tempTablePlaceholder = "{temp_table}";
                            finalScript =
                                $"{insertPart} SELECT {string.Join(", ", tempTableColumns)} FROM {tempTablePlaceholder}";
                        }
                    }

                    // Construire une seule fois la liste des colonnes de la table temporaire SANS la colonne id
                    List<string> tempTableColumnsWithoutId = new List<string>();
                    foreach (ColumnConfig col in columns)
                    {
                        string columnName = CleanTableName(col.Name);
                        tempTableColumnsWithoutId.Add($"`{columnName}`");
                    }

                    string columnsList = string.Join(", ", tempTableColumnsWithoutId);

                    // Si le script contient "SELECT * FROM {temp_table}", remplacer par une liste explicite de colonnes (sans id)
                    // Utiliser une expression régulière pour gérer les variations (espaces multiples, retours à la ligne, etc.)
                    var selectStarPattern = new System.Text.RegularExpressions.Regex(
                        @"SELECT\s+\*\s+FROM\s+\{temp_table\}",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase
                            | System.Text.RegularExpressions.RegexOptions.Singleline
                    );

                    if (selectStarPattern.IsMatch(finalScript))
                    {
                        // Remplacer SELECT * par la liste explicite de colonnes
                        finalScript = selectStarPattern.Replace(
                            finalScript,
                            $"SELECT {columnsList} FROM `{tempTableName}`"
                        );
                    }
                    // Si le pattern n'a pas matché, essayer une variante avec retours à la ligne
                    else if (
                        finalScript.Contains("SELECT")
                        && finalScript.Contains("*")
                        && finalScript.Contains("{temp_table}")
                    )
                    {
                        // Utiliser une regex plus flexible qui gère les retours à la ligne et espaces
                        var flexiblePattern = new System.Text.RegularExpressions.Regex(
                            @"SELECT\s*\*\s*FROM\s*\{temp_table\}",
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase
                                | System.Text.RegularExpressions.RegexOptions.Singleline
                        );

                        finalScript = flexiblePattern.Replace(
                            finalScript,
                            $"SELECT {columnsList} FROM `{tempTableName}`"
                        );
                    }

                    // Remplacer {temp_table} par le nom de la table temporaire (pour les autres cas)
                    // La table temporaire utilise le nom du fichier Excel directement
                    finalScript = finalScript.Replace("{temp_table}", $"`{tempTableName}`");

                    // Vérifier à nouveau après le remplacement de {temp_table} si SELECT * n'a pas encore été remplacé
                    // Vérifier si SELECT * est toujours présent avec le nom réel de la table
                    var selectStarWithRealTable = new System.Text.RegularExpressions.Regex(
                        @"SELECT\s*\*\s*FROM\s*`?"
                            + System.Text.RegularExpressions.Regex.Escape(tempTableName)
                            + @"`?",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase
                            | System.Text.RegularExpressions.RegexOptions.Singleline
                    );

                    if (selectStarWithRealTable.IsMatch(finalScript))
                    {
                        // Remplacer SELECT * par la liste explicite de colonnes
                        finalScript = selectStarWithRealTable.Replace(
                            finalScript,
                            $"SELECT {columnsList} FROM `{tempTableName}`"
                        );
                    }

                    // Remplacer {table_name} par le nom de la table de destination
                    finalScript = finalScript.Replace(
                        "{table_name}",
                        $"`{destinationTableNameForQuery}`"
                    );

                    // Si l'INSERT INTO ne spécifie pas les colonnes de destination, les ajouter explicitement (sans l'id)
                    // Cela évite l'erreur "Column count doesn't match" quand la table a un champ id AUTO_INCREMENT
                    // Détecter tout INSERT INTO ... SELECT qui n'a pas de liste de colonnes (pas de parenthèse ouvrante après le nom de la table)
                    var insertIntoWithoutColumnsPattern = new System.Text.RegularExpressions.Regex(
                        @"(INSERT\s+INTO\s+)([^\s\(]+)(\s+)(?![\(])SELECT",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase
                            | System.Text.RegularExpressions.RegexOptions.Singleline
                    );

                    if (insertIntoWithoutColumnsPattern.IsMatch(finalScript))
                    {
                        // Construire la liste des colonnes de destination (sans l'id)
                        string destinationColumnsList = string.Join(
                            ", ",
                            tempTableColumnsWithoutId
                        );

                        // Remplacer INSERT INTO table SELECT par INSERT INTO table (colonnes) SELECT
                        // Capturer le nom de la table (avec ou sans backticks)
                        finalScript = insertIntoWithoutColumnsPattern.Replace(
                            finalScript,
                            (match) =>
                            {
                                string insertPart = match.Groups[1].Value; // "INSERT INTO "
                                string destTableName = match.Groups[2].Value.Trim('`'); // Nom de la table sans backticks
                                string whitespace = match.Groups[3].Value; // Espaces/retours à la ligne

                                // Ajouter les backticks si nécessaire et la liste des colonnes
                                return $"{insertPart}`{destTableName}` ({destinationColumnsList}){whitespace}SELECT";
                            }
                        );
                    }

                    // Afficher la requête à exécuter
                    MessageBox.Show(
                        $"Requête SQL à exécuter:\n\n{finalScript}",
                        "Script à exécuter",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );

                    // Exécuter toutes les requêtes SQL du script (séparées par des point-virgules)
                    // Diviser le script en plusieurs requêtes
                    string[] statements = finalScript.Split(
                        new[] { ';' },
                        StringSplitOptions.RemoveEmptyEntries
                    );

                    int totalRowsAffected = 0;
                    int statementsExecuted = 0;

                    foreach (string statement in statements)
                    {
                        string trimmedStatement = statement.Trim();
                        if (!string.IsNullOrWhiteSpace(trimmedStatement))
                        {
                            try
                            {
                                using (
                                    MySqlCommand cmd = new MySqlCommand(
                                        trimmedStatement,
                                        connection
                                    )
                                )
                                {
                                    int rowsAffected = cmd.ExecuteNonQuery();
                                    totalRowsAffected += rowsAffected;
                                    statementsExecuted++;

                                    System.Diagnostics.Debug.WriteLine(
                                        $"Requête exécutée: {trimmedStatement.Substring(0, Math.Min(50, trimmedStatement.Length))}... - {rowsAffected} ligne(s) affectée(s)"
                                    );
                                }
                            }
                            catch (MySqlException ex)
                            {
                                // Ignorer l'erreur si la colonne existe déjà (erreur 1060) pour ALTER TABLE
                                if (
                                    ex.Number == 1060
                                    && trimmedStatement.ToUpper().Contains("ALTER TABLE")
                                )
                                {
                                    System.Diagnostics.Debug.WriteLine(
                                        $"Colonne déjà existante, ignorée: {ex.Message}"
                                    );
                                    statementsExecuted++;
                                    continue;
                                }
                                // Pour les autres erreurs, relancer l'exception
                                throw new Exception(
                                    $"Erreur lors de l'exécution de la requête SQL:\n\n{trimmedStatement}\n\nErreur: {ex.Message}",
                                    ex
                                );
                            }
                        }
                    }

                    rowsInserted = totalRowsAffected;

                    // Afficher un message après l'exécution des scripts du fichier XML
                    string message =
                        $"✅ Script SQL exécuté avec succès !\n\n📊 {statementsExecuted} requête(s) exécutée(s).\n📈 {totalRowsAffected} ligne(s) affectée(s) au total.";
                    MessageBox.Show(
                        message,
                        "Scripts exécutés",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                }
                else
                {
                    // Pas de script SQL : les données sont déjà dans la table temporaire
                    // On retourne le nombre de lignes insérées dans la table temporaire
                    rowsInserted = tempRowsInserted;
                }

                return rowsInserted;
            }
            finally
            {
                // Fermer la connexion seulement si elle a été créée par cette méthode
                if (
                    shouldCloseConnection
                    && connection != null
                    && connection.State == System.Data.ConnectionState.Open
                )
                {
                    connection.Close();
                    connection.Dispose();
                }
            }
        }

        // Échapper une valeur pour MySQL selon son type
        private string EscapeMySqlValue(object value, string xmlType)
        {
            if (value == null || value == DBNull.Value)
            {
                return "NULL";
            }

            switch (xmlType.ToLower())
            {
                case "string":
                case "str":
                    // Échapper les apostrophes et autres caractères spéciaux
                    string strValue = value.ToString().Replace("'", "''").Replace("\\", "\\\\");
                    return $"'{strValue}'";

                case "date":
                case "datetime":
                    // Convertir la date au format MySQL (YYYY-MM-DD)
                    return FormatDateForMySql(value);

                case "number":
                case "int":
                case "integer":
                    if (int.TryParse(value.ToString(), out int intValue))
                    {
                        return intValue.ToString();
                    }
                    return "0";

                case "double":
                    if (double.TryParse(value.ToString(), out double doubleValue))
                    {
                        return doubleValue.ToString(
                            System.Globalization.CultureInfo.InvariantCulture
                        );
                    }
                    return "0.0";

                case "decimal":
                    if (decimal.TryParse(value.ToString(), out decimal decimalValue))
                    {
                        return decimalValue.ToString(
                            System.Globalization.CultureInfo.InvariantCulture
                        );
                    }
                    return "0.0";

                case "bool":
                case "boolean":
                    if (TryParseBoolean(value, out bool boolValue))
                    {
                        return boolValue ? "1" : "0";
                    }
                    // Si la conversion échoue, retourner "0" par défaut
                    return "0";

                default:
                    string defaultStr = value.ToString().Replace("'", "''").Replace("\\", "\\\\");
                    return $"'{defaultStr}'";
            }
        }

        // Formater une date pour MySQL (YYYY-MM-DD)
        private string FormatDateForMySql(object value)
        {
            if (value == null || value == DBNull.Value)
            {
                return "NULL";
            }

            DateTime dateTime;

            // Si c'est déjà un DateTime
            if (value is DateTime dt)
            {
                dateTime = dt;
            }
            // Si c'est une string, essayer de la parser
            else if (value is string strValue)
            {
                // Essayer plusieurs formats de date
                string[] dateFormats = new string[]
                {
                    "dd/MM/yyyy HH:mm:ss",
                    "dd/MM/yyyy",
                    "dd-MM-yyyy HH:mm:ss",
                    "dd-MM-yyyy",
                    "yyyy-MM-dd HH:mm:ss",
                    "yyyy-MM-dd",
                    "MM/dd/yyyy HH:mm:ss",
                    "MM/dd/yyyy",
                };

                if (
                    DateTime.TryParseExact(
                        strValue.Trim(),
                        dateFormats,
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None,
                        out dateTime
                    )
                )
                {
                    // Conversion réussie
                }
                else if (DateTime.TryParse(strValue, out dateTime))
                {
                    // Essayer un parsing général
                }
                else
                {
                    // Si la conversion échoue, essayer de parser comme un nombre (format Excel)
                    if (double.TryParse(strValue, out double excelDate))
                    {
                        try
                        {
                            dateTime = DateTime.FromOADate(excelDate);
                        }
                        catch
                        {
                            // Si échec, retourner NULL
                            return "NULL";
                        }
                    }
                    else
                    {
                        // Impossible de convertir, retourner NULL
                        return "NULL";
                    }
                }
            }
            // Si c'est un nombre (format Excel)
            else if (value is double dblValue)
            {
                try
                {
                    dateTime = DateTime.FromOADate(dblValue);
                }
                catch
                {
                    return "NULL";
                }
            }
            else if (double.TryParse(value.ToString(), out double numericValue))
            {
                try
                {
                    dateTime = DateTime.FromOADate(numericValue);
                }
                catch
                {
                    return "NULL";
                }
            }
            else
            {
                // Impossible de convertir
                return "NULL";
            }

            // Formater au format MySQL (YYYY-MM-DD)
            return $"'{dateTime:yyyy-MM-dd}'";
        }

        // Enregistrer les données de la grille vers un fichier Excel
        // Retourne true si l'enregistrement a réussi, false sinon
        private bool EnregistrerDonnees()
        {
            try
            {
                // S'assurer que les dernières éditions sont validées
                gridView1.CloseEditor();
                gridView1.UpdateCurrentRow();

                if (_currentDataTable == null || _currentDataTable.Rows.Count == 0)
                {
                    MessageBox.Show(
                        "Aucune donnée à enregistrer.",
                        "Enregistrer",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    return false;
                }

                // Stratégie: si on connaît le fichier d'origine, tenter un remplacement atomique
                if (!string.IsNullOrWhiteSpace(_lastExcelFilePath))
                {
                    string original = _lastExcelFilePath;

                    if (IsFileLocked(original))
                    {
                        MessageBox.Show(
                            "Le fichier d'origine est ouvert dans Excel. Fermez-le puis réessayez, ou utilisez 'Enregistrer sous'.",
                            "Fichier verrouillé",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }

                    // Écrire dans un fichier temporaire, puis remplacer l'original
                    string tempPath = Path.Combine(
                        Path.GetTempPath(),
                        Guid.NewGuid().ToString() + ".xlsx"
                    );
                    WriteDataTableToExcel(tempPath, _currentDataTable);

                    // Si l'original existe, remplacement atomique, sinon simple move
                    if (File.Exists(original))
                    {
                        string backupPath = original + ".bak";
                        try
                        {
                            File.Replace(tempPath, original, backupPath, true);
                            if (File.Exists(backupPath))
                            {
                                try
                                {
                                    File.Delete(backupPath);
                                }
                                catch { }
                            }
                        }
                        catch
                        {
                            // fallback: copier par dessus si Replace indisponible
                            File.Copy(tempPath, original, true);
                            try
                            {
                                File.Delete(tempPath);
                            }
                            catch { }
                        }
                    }
                    else
                    {
                        File.Move(tempPath, original);
                    }

                    MessageBox.Show(
                        $"Données enregistrées avec succès dans:\n{original}",
                        "Enregistrer",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    return true;
                }
                else
                {
                    // Pas de fichier d'origine connu → proposer 'Enregistrer sous'
                    string targetPath;
                    using (SaveFileDialog sfd = new SaveFileDialog())
                    {
                        sfd.Filter = "Fichiers Excel (*.xlsx)|*.xlsx";
                        sfd.Title = "Enregistrer les données dans un fichier Excel";
                        sfd.FileName = "export.xlsx";
                        if (sfd.ShowDialog() != DialogResult.OK)
                            return false; // L'utilisateur a annulé
                        targetPath = sfd.FileName;
                    }

                    if (File.Exists(targetPath) && IsFileLocked(targetPath))
                    {
                        MessageBox.Show(
                            "Le fichier cible est ouvert dans Excel. Fermez-le puis réessayez.",
                            "Fichier verrouillé",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                        return false;
                    }

                    WriteDataTableToExcel(targetPath, _currentDataTable);
                    _lastExcelFilePath = targetPath;
                    MessageBox.Show(
                        $"Données enregistrées avec succès dans:\n{targetPath}",
                        "Enregistrer",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    return true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de l'enregistrement: {ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
        }

        // Gestionnaire d'événement pour le bouton Enregistrer
        private void enregistrerButton_Click(object sender, EventArgs e)
        {
            EnregistrerDonnees();
        }

        // Écrit un DataTable vers un fichier Excel (remplace le contenu existant)
        private void WriteDataTableToExcel(string filePath, DataTable data)
        {
            using (var package = new ExcelPackage(new FileInfo(filePath)))
            {
                var worksheet =
                    package.Workbook.Worksheets.FirstOrDefault() ?? package.Workbook.Worksheets.Add(
                        "Feuil1"
                    );

                worksheet.Cells.Clear();

                // En-têtes
                for (int c = 0; c < data.Columns.Count; c++)
                {
                    worksheet.Cells[1, c + 1].Value = data.Columns[c].ColumnName;
                }

                // Lignes
                for (int r = 0; r < data.Rows.Count; r++)
                {
                    for (int c = 0; c < data.Columns.Count; c++)
                    {
                        object value = data.Rows[r][c];
                        worksheet.Cells[r + 2, c + 1].Value = value is DateTime dt
                            ? dt
                            : (value == DBNull.Value ? null : value);
                    }
                }

                using (var range = worksheet.Cells[1, 1, 1, data.Columns.Count])
                {
                    range.Style.Font.Bold = true;
                }
                if (worksheet.Dimension != null)
                {
                    worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                }

                package.Save();
            }
        }

        // Détecte si un fichier est verrouillé par un autre processus (ex: Excel ouvert)
        private bool IsFileLocked(string path)
        {
            try
            {
                using (
                    var stream = new FileStream(
                        path,
                        FileMode.Open,
                        FileAccess.ReadWrite,
                        FileShare.None
                    )
                )
                {
                    // Ouverture OK → non verrouillé
                }
                return false;
            }
            catch (IOException)
            {
                return true;
            }
            catch (UnauthorizedAccessException)
            {
                return true;
            }
        }

        // Fonction pour charger un fichier CSV dans un DataTable
        private DataTable LoadCsvFile(string csvFilePath)
        {
            DataTable csvData = new DataTable();

            try
            {
                // Lire toutes les lignes du fichier CSV
                string[] lines = File.ReadAllLines(csvFilePath, Encoding.UTF8);

                if (lines.Length == 0)
                {
                    throw new InvalidOperationException("Le fichier CSV est vide");
                }

                // Parser la première ligne comme en-têtes
                string[] headers = ParseCsvLine(lines[0]);

                // Créer les colonnes du DataTable avec les noms d'en-tête
                foreach (string header in headers)
                {
                    string columnName = header.Trim();
                    if (string.IsNullOrEmpty(columnName))
                    {
                        columnName = $"Column{csvData.Columns.Count + 1}";
                    }
                    // Éviter les doublons de noms de colonnes
                    string uniqueColumnName = columnName;
                    int counter = 1;
                    while (csvData.Columns.Contains(uniqueColumnName))
                    {
                        uniqueColumnName = $"{columnName}_{counter}";
                        counter++;
                    }
                    csvData.Columns.Add(uniqueColumnName, typeof(object));
                }

                // Parser les lignes de données (en commençant à la ligne 1 si la ligne 0 est l'en-tête)
                for (int rowIndex = 1; rowIndex < lines.Length; rowIndex++)
                {
                    if (string.IsNullOrWhiteSpace(lines[rowIndex]))
                    {
                        continue; // Ignorer les lignes vides
                    }

                    string[] values = ParseCsvLine(lines[rowIndex]);
                    DataRow dataRow = csvData.NewRow();

                    // Remplir les valeurs (gérer le cas où il y a plus ou moins de colonnes que prévu)
                    for (int colIndex = 0; colIndex < csvData.Columns.Count; colIndex++)
                    {
                        if (colIndex < values.Length)
                        {
                            string value = values[colIndex]?.Trim();
                            dataRow[colIndex] = string.IsNullOrEmpty(value)
                                ? DBNull.Value
                                : (object)value;
                        }
                        else
                        {
                            dataRow[colIndex] = DBNull.Value;
                        }
                    }

                    csvData.Rows.Add(dataRow);
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Erreur lors de la lecture du fichier CSV: {ex.Message}",
                    ex
                );
            }

            return csvData;
        }

        // Fonction pour parser une ligne CSV en tenant compte des guillemets et des virgules
        private string[] ParseCsvLine(string line)
        {
            List<string> fields = new List<string>();
            bool inQuotes = false;
            StringBuilder currentField = new StringBuilder();

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];

                if (c == '"')
                {
                    if (inQuotes && i + 1 < line.Length && line[i + 1] == '"')
                    {
                        // Guillemet échappé (double guillemet)
                        currentField.Append('"');
                        i++; // Passer le guillemet suivant
                    }
                    else
                    {
                        // Basculer l'état des guillemets
                        inQuotes = !inQuotes;
                    }
                }
                else if (c == ',' && !inQuotes)
                {
                    // Fin du champ
                    fields.Add(currentField.ToString());
                    currentField.Clear();
                }
                else
                {
                    currentField.Append(c);
                }
            }

            // Ajouter le dernier champ
            fields.Add(currentField.ToString());

            return fields.ToArray();
        }

        // Fonction pour traiter les fichiers XML et Excel/CSV
        public void ProcessXmlAndExcelFiles(string xmlFilePath, string excelFilePath)
        {
            try
            {
                // 1. Lire le fichier XML pour obtenir la configuration
                XmlDocument xmlDoc = new XmlDocument();

                // Debug: Vérifier le contenu du fichier XML
                string xmlContent = File.ReadAllText(xmlFilePath, Encoding.UTF8);
                System.Diagnostics.Debug.WriteLine(
                    $"XML Content: {xmlContent.Substring(0, Math.Min(200, xmlContent.Length))}"
                );

                try
                {
                    xmlDoc.Load(xmlFilePath);
                }
                catch (XmlException xmlEx)
                {
                    MessageBox.Show(
                        $"Erreur de parsing XML : {xmlEx.Message}\nLigne: {xmlEx.LineNumber}, Position: {xmlEx.LinePosition}",
                        "Erreur XML",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return;
                }

                // Note: La validation de la structure XML est maintenant faite dans Form1
                // avant que le fichier ne soit chargé dans XmlDataManager

                // Extraire la ligne de début et les colonnes
                int startLine = 2; // Valeur par défaut
                XmlNode lineNode = xmlDoc.SelectSingleNode("//line");
                if (lineNode != null)
                {
                    int.TryParse(lineNode.InnerText, out startLine);
                }

                // Extraire les colonnes
                List<ColumnConfig> columns = new List<ColumnConfig>();
                XmlNodeList columnNodes = xmlDoc.SelectNodes("//colonne");
                foreach (XmlNode columnNode in columnNodes)
                {
                    ColumnConfig col = new ColumnConfig
                    {
                        Name = columnNode.Attributes["nom"]?.Value ?? "",
                        Type = columnNode.Attributes["type"]?.Value ?? "string",
                        Nullable = columnNode.Attributes["nullable"]?.Value ?? "null",
                        ExcelColumnName = columnNode.Attributes["colonneExcel"]?.Value ?? "", // Mapping par nom de colonne Excel
                        // Par défaut, si checkDuplication n'est pas défini, on ne vérifie pas les doublons
                        CheckDuplication =
                            columnNode.Attributes["checkDuplication"] == null
                                ? false
                                : (
                                    columnNode.Attributes["checkDuplication"].Value.ToLower()
                                        == "true"
                                    || columnNode.Attributes["checkDuplication"].Value == "1"
                                ),
                    };
                    // Lire maxlength si présent
                    if (
                        columnNode.Attributes["maxlength"] != null
                        && int.TryParse(columnNode.Attributes["maxlength"].Value, out int maxLength)
                    )
                    {
                        col.MaxLength = maxLength;
                    }
                    columns.Add(col);
                }

                // 2. Lire le fichier Excel avec EPPlus
                DataTable excelData = new DataTable();

                using (var package = new ExcelPackage(new FileInfo(excelFilePath)))
                {
                    var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                    if (worksheet == null)
                    {
                        throw new InvalidOperationException(
                            "Aucune feuille trouvée dans le fichier Excel"
                        );
                    }

                    // Créer les colonnes du DataTable avec les vrais noms des colonnes Excel
                    int colCount = worksheet.Dimension.End.Column;
                    for (int col = 1; col <= colCount; col++)
                    {
                        // Utiliser le nom de la colonne Excel (A, B, C, etc.) ou la valeur de la première ligne
                        string columnName = GetColumnName(col);

                        // Essayer d'obtenir le nom de la colonne depuis la première ligne
                        var headerCell = worksheet.Cells[1, col].Value;
                        if (headerCell != null && !string.IsNullOrWhiteSpace(headerCell.ToString()))
                        {
                            columnName = headerCell.ToString().Trim();
                        }

                        excelData.Columns.Add(columnName, typeof(object));
                    }

                    // Lire les données
                    int rowCount = worksheet.Dimension.End.Row;
                    for (int row = 1; row <= rowCount; row++)
                    {
                        DataRow dataRow = excelData.NewRow();
                        for (int col = 1; col <= colCount; col++)
                        {
                            var cellValue = worksheet.Cells[row, col].Value;
                            dataRow[col - 1] = cellValue ?? DBNull.Value;
                        }
                        excelData.Rows.Add(dataRow);
                    }
                }

                // 3. Préparer les mappings pour toutes les colonnes (avant la création du DataTable)
                // On suppose que toutes les colonnes définies dans le XML doivent être présentes dans Excel
                // Structure pour suivre les mappings effectués
                var mappingSummary =
                    new List<(string xmlColumn, string excelColumn, string mappingType)>();
                var mappingErrors = new List<string>(); // Liste des erreurs de mapping
                var columnMappings =
                    new Dictionary<int, (int excelIndex, string excelName, string mappingType)>();
                var columnDisplayNames = new List<string>(); // Noms Excel pour l'affichage dans la grille

                for (int colIndex = 0; colIndex < columns.Count; colIndex++)
                {
                    ColumnConfig colConfig = columns[colIndex];
                    int? excelColIndex = null;
                    string mappingType = "";
                    string excelColumnName = "";

                    // On suppose que toutes les colonnes XML ont leur attribut 'colonneExcel' défini
                    // Toutes les colonnes définies dans le XML sont obligatoires et doivent être trouvées dans Excel
                    if (string.IsNullOrWhiteSpace(colConfig.ExcelColumnName))
                    {
                        // colonneExcel non spécifié dans le XML - ERREUR car toutes les colonnes XML sont obligatoires
                        string error =
                            $"Colonne XML '{colConfig.Name}' → Attribut 'colonneExcel' manquant dans le XML. Toutes les colonnes définies dans le XML doivent avoir leur correspondance Excel.";
                        mappingErrors.Add(error);
                        System.Diagnostics.Debug.WriteLine($"❌ ERREUR: {error}");
                        // Utiliser le nom XML en fallback pour permettre l'affichage de l'erreur
                        columnDisplayNames.Add(colConfig.Name);
                        continue; // Passer à la colonne suivante
                    }

                    // Rechercher la colonne Excel correspondante
                    excelColIndex = FindExcelColumnIndex(excelData, colConfig.ExcelColumnName);

                    if (excelColIndex != null)
                    {
                        // Colonne trouvée avec succès
                        excelColumnName = excelData.Columns[excelColIndex.Value].ColumnName;
                        mappingType = "Explicite";
                        columnMappings[colIndex] = (
                            excelColIndex.Value,
                            excelColumnName,
                            mappingType
                        );
                        mappingSummary.Add((colConfig.Name, excelColumnName, mappingType));
                        // Utiliser le nom Excel pour l'affichage dans la grille
                        columnDisplayNames.Add(excelColumnName);
                    }
                    else
                    {
                        // Colonne Excel non trouvée - ERREUR car toutes les colonnes XML sont obligatoires
                        string error =
                            $"Colonne XML '{colConfig.Name}' → Colonne Excel '{colConfig.ExcelColumnName}' non trouvée dans le fichier Excel. Toutes les colonnes définies dans le XML doivent être présentes dans Excel.";
                        mappingErrors.Add(error);
                        System.Diagnostics.Debug.WriteLine($"❌ ERREUR: {error}");
                        // Utiliser le nom attendu (colonneExcel) pour l'affichage même si non trouvé
                        columnDisplayNames.Add(colConfig.ExcelColumnName);
                    }
                }

                // 4. Créer un DataTable pour la grid avec les colonnes configurées
                // Utiliser les noms Excel pour l'affichage dans la grille
                DataTable dataTable = new DataTable();

                // Ajouter les colonnes au DataTable avec les noms Excel
                for (int colIndex = 0; colIndex < columns.Count; colIndex++)
                {
                    string displayName = columnDisplayNames[colIndex];
                    dataTable.Columns.Add(displayName, typeof(object));
                }

                // Afficher toutes les erreurs de mapping en une seule fois et arrêter le traitement
                if (mappingErrors.Count > 0)
                {
                    string errorMessage = "❌ Erreurs de mapping détectées:\n\n";
                    errorMessage +=
                        "IMPORTANT: Toutes les colonnes définies dans le XML sont obligatoires et doivent être présentes dans le fichier Excel.\n\n";
                    errorMessage += string.Join(
                        "\n",
                        mappingErrors.Select((err, idx) => $"{idx + 1}. {err}")
                    );
                    errorMessage +=
                        "\n\nVérifiez que:\n"
                        + "• Toutes les colonnes définies dans le XML ont leur attribut 'colonneExcel' spécifié\n"
                        + "• Toutes ces colonnes Excel existent dans le fichier Excel (noms exacts, respect de la casse)";
                    errorMessage +=
                        "\n\nLe traitement a été interrompu. Veuillez corriger les erreurs avant de continuer.";

                    MessageBox.Show(
                        errorMessage,
                        "Erreurs de mapping",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );

                    // Arrêter le traitement - ne pas continuer avec les étapes suivantes
                    return;
                }

                for (int i = startLine - 1; i < excelData.Rows.Count; i++)
                {
                    DataRow sourceRow = excelData.Rows[i];
                    DataRow dataRow = dataTable.NewRow();
                    bool hasData = false;

                    for (int colIndex = 0; colIndex < columns.Count; colIndex++)
                    {
                        ColumnConfig colConfig = columns[colIndex];
                        int? excelColIndex = null;

                        // Utiliser le mapping préparé (uniquement via colonneExcel du XML)
                        if (columnMappings.TryGetValue(colIndex, out var mapping))
                        {
                            excelColIndex = mapping.excelIndex;
                        }

                        // Si on a trouvé un index valide, copier la valeur
                        if (
                            excelColIndex.HasValue
                            && excelColIndex.Value < sourceRow.ItemArray.Length
                        )
                        {
                            var cellValue = sourceRow.ItemArray[excelColIndex.Value];
                            if (cellValue != null && cellValue != DBNull.Value)
                            {
                                try
                                {
                                    dataRow[colIndex] = ConvertValue(cellValue, colConfig.Type);
                                    hasData = true;
                                }
                                catch (Exception ex)
                                {
                                    // En cas d'erreur de conversion, garder la valeur originale
                                    System.Diagnostics.Debug.WriteLine(
                                        $"Erreur conversion ligne {i + 1}, colonne XML '{colConfig.Name}' (Excel index {excelColIndex.Value}): {ex.Message}"
                                    );
                                    dataRow[colIndex] = cellValue;
                                    hasData = true;
                                }
                            }
                        }
                    }

                    if (hasData)
                    {
                        dataTable.Rows.Add(dataRow);
                    }
                }

                // 5. Afficher les données dans la grid
                _currentDataTable = dataTable;
                _lastColumnsConfig = columns;
                gridControl1.DataSource = dataTable;

                // Optimiser l'affichage des colonnes
                gridView1.BestFitColumns();

                // Ajuster la taille de la grille pour utiliser tout l'espace disponible
                AdjustGridSize();

                // Configuration des options de colonnes pour permettre le scroll horizontal
                foreach (DevExpress.XtraGrid.Columns.GridColumn column in gridView1.Columns)
                {
                    column.OptionsColumn.AllowSort = DevExpress.Utils.DefaultBoolean.False;
                    column.OptionsColumn.AllowEdit = true;
                    column.OptionsColumn.AllowFocus = true;

                    // Permettre le redimensionnement des colonnes pour le scroll horizontal
                    column.OptionsColumn.FixedWidth = false;

                    // Formater les colonnes de type date pour afficher uniquement la date sans l'heure
                    if (columns != null && columnDisplayNames != null)
                    {
                        // Trouver l'index de la colonne dans columns en utilisant le FieldName
                        string fieldName = column.FieldName;
                        int colIndex = columnDisplayNames.IndexOf(fieldName);
                        if (colIndex >= 0 && colIndex < columns.Count)
                        {
                            ColumnConfig colConfig = columns[colIndex];
                            if (
                                colConfig != null
                                && colConfig.Type != null
                                && colConfig.Type.ToLower() == "date"
                            )
                            {
                                column.DisplayFormat.FormatString = "dd/MM/yyyy";
                                column.DisplayFormat.FormatType = DevExpress
                                    .Utils
                                    .FormatType
                                    .DateTime;
                            }
                        }
                    }
                }

                // Ajuster les largeurs des colonnes après leur configuration
                AdjustColumnWidths();

                // 6. Valider les données et colorer les cellules non compatibles
                ValidateDataAndColorColumns(dataTable, columns);

                // 6.5. Debug : afficher les détails de validation
                DebugValidationResults(dataTable, columns);

                // Debug : afficher les cellules invalides détectées
                System.Diagnostics.Debug.WriteLine($"=== VALIDATION TERMINÉE ===");
                System.Diagnostics.Debug.WriteLine(
                    $"Total colonnes Excel: {excelData.Columns.Count}"
                );
                System.Diagnostics.Debug.WriteLine($"Total colonnes XML: {columns.Count}");
                System.Diagnostics.Debug.WriteLine(
                    $"Total cellules invalides: {_invalidCells.Count}"
                );

                // Debug: afficher toutes les colonnes Excel
                for (int i = 0; i < excelData.Columns.Count; i++)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Colonne Excel {i}: {excelData.Columns[i].ColumnName}"
                    );
                }

                // Debug: afficher toutes les colonnes XML
                for (int i = 0; i < columns.Count; i++)
                {
                    System.Diagnostics.Debug.WriteLine($"Colonne XML {i}: {columns[i].Name}");
                }

                // Debug: afficher toutes les colonnes de la grid
                System.Diagnostics.Debug.WriteLine(
                    $"Total colonnes Grid: {gridView1.Columns.Count}"
                );
                for (int i = 0; i < gridView1.Columns.Count; i++)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Colonne Grid {i}: '{gridView1.Columns[i].Caption}' (FieldName: '{gridView1.Columns[i].FieldName}')"
                    );
                }

                foreach (var cell in _invalidCells)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Cellule invalide: Row={cell.RowIndex}, Col={cell.ColumnIndex}, Name={cell.ColumnName}, Value='{cell.CellValue}', Error={cell.ErrorReason}"
                    );
                }

                // 7. Forcer la mise à jour de la vue (conserver le focus pour l'édition)
                gridView1.RefreshData();

                // 8. Afficher les résultats de validation avec détails des contraintes
                if (_invalidCells.Count > 0 || _duplicateRows.Count > 0)
                {
                    ShowBusy("Veuillez patienter", "Préparation de l'affichage des erreurs...");
                    try
                    {
                        var report = BuildValidationErrorsReport(columns);
                        string title = "⚠️ Contraintes XML non respectées";
                        if (_duplicateRows.Count > 0)
                        {
                            title += " et lignes dupliquées détectées";
                        }
                        ShowScrollablePopup(title, report);
                    }
                    finally
                    {
                        HideBusy();
                    }
                }
                else
                {
                    MessageBox.Show(
                        $"✅ Toutes les cellules respectent les contrôles de saisie XML !\n\n📊 {dataTable.Rows.Count} lignes chargées avec succès.\n✅ Aucune ligne dupliquée détectée.",
                        "Validation réussie",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors du traitement des fichiers : {ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Vérifier s'il y a des problèmes de mapping
        private bool HasMappingProblems(
            List<(string xmlColumn, string excelColumn, string mappingType)> mappingSummary,
            List<ColumnConfig> columns,
            List<string> mappingErrors
        )
        {
            // 1. Vérifier s'il y a des erreurs de mapping
            if (mappingErrors != null && mappingErrors.Count > 0)
            {
                return true;
            }

            // 2. Vérifier s'il y a des colonnes XML non mappées
            foreach (var column in columns)
            {
                var mapping = mappingSummary.FirstOrDefault(m => m.xmlColumn == column.Name);
                if (string.IsNullOrEmpty(mapping.xmlColumn))
                {
                    // Colonne non mappée trouvée
                    return true;
                }
            }

            // Aucun problème détecté
            return false;
        }

        // Construire le résumé du mapping des colonnes
        private string BuildMappingSummaryReport(
            List<(string xmlColumn, string excelColumn, string mappingType)> mappingSummary,
            DataTable excelData,
            List<ColumnConfig> columns,
            int rowCount
        )
        {
            StringBuilder report = new StringBuilder();
            report.AppendLine("📋 RÉSUMÉ DU MAPPING DES COLONNES");
            report.AppendLine("=".PadRight(60, '='));
            report.AppendLine();
            report.AppendLine($"📊 Statistiques générales:");
            report.AppendLine($"   • Colonnes XML: {columns.Count}");
            report.AppendLine($"   • Colonnes Excel: {excelData.Columns.Count}");
            report.AppendLine($"   • Lignes importées: {rowCount}");
            report.AppendLine();

            // Compter le nombre de colonnes mappées (uniquement explicite)
            int explicitCount = mappingSummary.Count(m => m.mappingType == "Explicite");

            report.AppendLine($"🔗 Mapping:");
            report.AppendLine($"   • Colonnes mappées (explicite via XML): {explicitCount}");
            report.AppendLine();

            report.AppendLine($"📝 Détail des mappings:");
            report.AppendLine("-".PadRight(80, '-'));

            for (int i = 0; i < columns.Count; i++)
            {
                var mapping = mappingSummary.FirstOrDefault(m => m.xmlColumn == columns[i].Name);

                if (!string.IsNullOrEmpty(mapping.xmlColumn))
                {
                    // Tous les mappings sont explicites (définis dans le XML)
                    report.AppendLine(
                        $"📌 {mapping.xmlColumn} → {mapping.excelColumn} (Explicite)"
                    );
                }
                else
                {
                    // Colonne non mappée
                    report.AppendLine($"⚠️ {columns[i].Name} → (non mappée)");
                }
            }

            report.AppendLine();
            report.AppendLine("=".PadRight(60, '='));

            return report.ToString();
        }

        // Afficher un contenu long dans une fenêtre modale défilante
        private void ShowScrollablePopup(string title, string content)
        {
            try
            {
                using (Form dialog = new Form())
                {
                    dialog.Text = title;
                    dialog.StartPosition = FormStartPosition.CenterParent;
                    dialog.Size = new Size(
                        Math.Min(1200, this.Width - 40),
                        Math.Min(700, this.Height - 40)
                    );
                    dialog.MinimizeBox = false;
                    dialog.MaximizeBox = true;
                    dialog.ShowIcon = false;

                    RichTextBox richText = new RichTextBox();
                    richText.ReadOnly = true;
                    richText.WordWrap = false;
                    richText.Font = new Font("Consolas", 9F);
                    richText.BackColor = Color.LightYellow;
                    richText.Dock = DockStyle.Fill;
                    richText.BorderStyle = BorderStyle.None;
                    richText.ScrollBars = RichTextBoxScrollBars.Both;

                    // Remplir avec couleurs selon le contenu
                    AppendColoredContent(richText, content);
                    // Positionner l'affichage en haut par défaut
                    richText.SelectionStart = 0;
                    richText.SelectionLength = 0;
                    richText.ScrollToCaret();

                    Button closeButton = new Button();
                    closeButton.Text = "Fermer";
                    closeButton.DialogResult = DialogResult.OK;
                    closeButton.AutoSize = true;

                    Button copyButton = new Button();
                    copyButton.Text = "Copier";
                    copyButton.AutoSize = true;

                    copyButton.Click += (s, e) =>
                    {
                        try
                        {
                            Clipboard.SetText(richText.Text);
                        }
                        catch { }
                    };

                    FlowLayoutPanel buttonsPanel = new FlowLayoutPanel();
                    buttonsPanel.Dock = DockStyle.Bottom;
                    buttonsPanel.FlowDirection = FlowDirection.RightToLeft;
                    buttonsPanel.Padding = new Padding(10, 5, 10, 5);
                    buttonsPanel.Height = 40;
                    buttonsPanel.Controls.Add(closeButton);
                    buttonsPanel.Controls.Add(copyButton);

                    dialog.Controls.Add(richText);
                    dialog.Controls.Add(buttonsPanel);
                    dialog.AcceptButton = closeButton;

                    // S'assurer que l'affichage reste en haut à l'ouverture
                    dialog.Shown += (s, e) =>
                    {
                        try
                        {
                            richText.SelectionStart = 0;
                            richText.SelectionLength = 0;
                            richText.ScrollToCaret();
                        }
                        catch { }
                    };

                    dialog.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de l'affichage du popup: {ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Ajoute du texte coloré dans un RichTextBox en fonction des préfixes connus
        private void AppendColoredContent(RichTextBox richText, string content)
        {
            try
            {
                if (string.IsNullOrEmpty(content))
                {
                    return;
                }

                string[] lines = content.Replace("\r\n", "\n").Split('\n');
                foreach (string raw in lines)
                {
                    string line = raw ?? string.Empty;
                    Color color = Color.Black;
                    FontStyle style = FontStyle.Regular;

                    if (line.StartsWith("🔴"))
                    {
                        color = Color.DarkRed;
                        style = FontStyle.Bold;
                    }
                    else if (line.StartsWith("📊"))
                    {
                        color = Color.DarkOrange;
                        style = FontStyle.Bold;
                    }
                    else if (line.StartsWith("📋 COLONNE"))
                    {
                        color = Color.DarkCyan;
                        style = FontStyle.Bold;
                    }
                    else if (line.Contains("❌"))
                    {
                        color = Color.Red;
                        style = FontStyle.Bold;
                    }
                    else if (
                        line.TrimStart().StartsWith("• Ligne")
                        || line.TrimStart().StartsWith("... et")
                    )
                    {
                        color = Color.DimGray;
                        style = FontStyle.Regular;
                    }
                    else if (line.Contains("💡 Contrainte attendue"))
                    {
                        color = Color.RoyalBlue;
                        style = FontStyle.Italic;
                    }
                    else if (line.Trim('─').Length == 0 && line.Contains("─"))
                    {
                        color = Color.Gray;
                        style = FontStyle.Regular;
                    }

                    AppendColoredLine(richText, line, color, style);
                }
            }
            catch
            {
                richText.AppendText(content);
            }
        }

        private void AppendColoredLine(
            RichTextBox richText,
            string text,
            Color color,
            FontStyle style
        )
        {
            int start = richText.TextLength;
            string line = text + Environment.NewLine;
            richText.AppendText(line);
            richText.Select(start, line.Length);
            richText.SelectionColor = color;
            richText.SelectionFont = new Font(richText.Font, style);
            richText.Select(richText.TextLength, 0);
        }

        // Récupérer le contenu de la table temporaire pour l'affichage
        private string GetTableContentForDisplay(string tableName, MySqlConnection connection)
        {
            StringBuilder content = new StringBuilder();

            try
            {
                // Compter le nombre de lignes
                int rowCount = 0;
                using (
                    MySqlCommand countCmd = new MySqlCommand(
                        $"SELECT COUNT(*) FROM `{tableName}`",
                        connection
                    )
                )
                {
                    rowCount = Convert.ToInt32(countCmd.ExecuteScalar());
                }

                content.AppendLine($"📊 Table temporaire: `{tableName}`");
                content.AppendLine($"📈 Nombre total de lignes: {rowCount}");
                content.AppendLine("─".PadRight(80, '─'));

                if (rowCount > 0)
                {
                    // Récupérer les colonnes
                    List<string> columnNames = new List<string>();
                    using (
                        MySqlCommand descCmd = new MySqlCommand(
                            $"DESCRIBE `{tableName}`",
                            connection
                        )
                    )
                    {
                        using (MySqlDataReader reader = descCmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                columnNames.Add(reader.GetString(0));
                            }
                        }
                    }

                    content.AppendLine(
                        $"📋 Colonnes ({columnNames.Count}): {string.Join(", ", columnNames)}"
                    );
                    content.AppendLine("─".PadRight(80, '─'));

                    // Récupérer les données (limité aux 20 premières lignes pour l'affichage)
                    int limitRows = Math.Min(20, rowCount);
                    using (
                        MySqlCommand selectCmd = new MySqlCommand(
                            $"SELECT * FROM `{tableName}` LIMIT {limitRows}",
                            connection
                        )
                    )
                    {
                        using (MySqlDataReader reader = selectCmd.ExecuteReader())
                        {
                            if (reader.HasRows)
                            {
                                int rowNum = 0;
                                while (reader.Read() && rowNum < limitRows)
                                {
                                    rowNum++;
                                    content.AppendLine($"\n🔹 Ligne {rowNum}:");

                                    for (int i = 0; i < reader.FieldCount; i++)
                                    {
                                        string columnName = reader.GetName(i);
                                        object value = reader.IsDBNull(i)
                                            ? "NULL"
                                            : reader.GetValue(i);
                                        string valueStr = value?.ToString() ?? "NULL";

                                        // Limiter la longueur des valeurs pour l'affichage
                                        if (valueStr.Length > 50)
                                        {
                                            valueStr = valueStr.Substring(0, 47) + "...";
                                        }

                                        content.AppendLine($"   • {columnName}: {valueStr}");
                                    }
                                }

                                if (rowCount > limitRows)
                                {
                                    content.AppendLine(
                                        $"\n... ({rowCount - limitRows} lignes supplémentaires non affichées)"
                                    );
                                }
                            }
                        }
                    }
                }
                else
                {
                    content.AppendLine("⚠️ La table est vide (aucune ligne insérée).");
                }
            }
            catch (Exception ex)
            {
                content.AppendLine($"❌ Erreur lors de la récupération du contenu: {ex.Message}");
            }

            return content.ToString();
        }

        // Classe pour stocker la configuration des colonnes
        public class ColumnConfig
        {
            public string Name { get; set; }
            public string Type { get; set; }
            public string Nullable { get; set; }
            public int? MaxLength { get; set; }
            public string ExcelColumnName { get; set; } // Nom de la colonne Excel pour le mapping par nom
            public bool CheckDuplication { get; set; } // Indique si cette colonne doit être utilisée pour la détection des doublons
        }

        // Fonction pour convertir un numéro de colonne en nom de colonne Excel (A, B, C, etc.)
        private string GetColumnName(int columnNumber)
        {
            string columnName = "";
            while (columnNumber > 0)
            {
                columnNumber--;
                columnName = (char)('A' + columnNumber % 26) + columnName;
                columnNumber /= 26;
            }
            return columnName;
        }

        // Fonction pour trouver l'index d'une colonne Excel par son nom
        private int? FindExcelColumnIndex(DataTable excelData, string columnName)
        {
            if (string.IsNullOrWhiteSpace(columnName))
                return null;

            // Normaliser les noms pour la comparaison (supprimer les espaces multiples, etc.)
            string normalizedColumnName = columnName.Trim();

            // Rechercher par nom exact (insensible à la casse)
            for (int i = 0; i < excelData.Columns.Count; i++)
            {
                string excelColumnName = excelData.Columns[i].ColumnName.Trim();

                // Correspondance exacte (insensible à la casse)
                if (
                    string.Equals(
                        excelColumnName,
                        normalizedColumnName,
                        StringComparison.OrdinalIgnoreCase
                    )
                )
                {
                    return i;
                }

                // Correspondance avec underscores remplacés par espaces
                string excelNameNoUnderscore = excelColumnName.Replace("_", " ");
                string searchNameNoUnderscore = normalizedColumnName.Replace("_", " ");
                if (
                    string.Equals(
                        excelNameNoUnderscore,
                        searchNameNoUnderscore,
                        StringComparison.OrdinalIgnoreCase
                    )
                )
                {
                    return i;
                }

                // Correspondance avec espaces supprimés
                string excelNameNoSpaces = excelColumnName.Replace(" ", "");
                string searchNameNoSpaces = normalizedColumnName.Replace(" ", "");
                if (
                    string.Equals(
                        excelNameNoSpaces,
                        searchNameNoSpaces,
                        StringComparison.OrdinalIgnoreCase
                    )
                )
                {
                    return i;
                }
            }

            // Si pas trouvé, retourner null
            return null;
        }

        // Fonction pour obtenir le type de colonne .NET
        private Type GetColumnType(string xmlType)
        {
            switch (xmlType.ToLower())
            {
                case "string":
                    return typeof(string);
                case "number":
                case "int":
                    return typeof(int);
                case "double":
                case "decimal":
                    return typeof(double);
                case "date":
                    return typeof(DateTime);
                case "bool":
                case "boolean":
                    return typeof(bool);
                default:
                    return typeof(string);
            }
        }

        // Fonction pour détecter le format utilisé dans une colonne booléenne en analysant toutes les valeurs valides
        private string DetectBooleanFormatInColumn(
            DataTable dataTable,
            int columnIndex,
            string columnName
        )
        {
            if (dataTable == null || columnIndex < 0 || columnIndex >= dataTable.Columns.Count)
                return "( true , false )";

            int trueFalseCount = 0;
            int vraiFauxCount = 0;
            int numericCount = 0;

            try
            {
                // Analyser toutes les valeurs valides de la colonne
                for (int rowIndex = 0; rowIndex < dataTable.Rows.Count; rowIndex++)
                {
                    object cellValue = dataTable.Rows[rowIndex][columnIndex];

                    if (cellValue == null || cellValue == DBNull.Value)
                        continue;

                    string valStr = cellValue.ToString().Trim().ToLower();

                    // Vérifier si c'est true/false
                    if (valStr == "true" || valStr == "false")
                    {
                        trueFalseCount++;
                    }
                    // Vérifier si c'est vrai/faux
                    else if (valStr == "vrai" || valStr == "faux")
                    {
                        vraiFauxCount++;
                    }
                    // Vérifier si c'est 1/0
                    else if (
                        int.TryParse(valStr, out int intValue) && (intValue == 1 || intValue == 0)
                    )
                    {
                        numericCount++;
                    }
                }

                // Déterminer le format dominant
                if (vraiFauxCount > trueFalseCount && vraiFauxCount > numericCount)
                {
                    return "( vrai , faux )";
                }
                else if (numericCount > trueFalseCount && numericCount > vraiFauxCount)
                {
                    return "( 1 , 0 )";
                }
                else if (trueFalseCount > 0)
                {
                    return "( true , false )";
                }
                else if (vraiFauxCount > 0)
                {
                    return "( vrai , faux )";
                }
                else if (numericCount > 0)
                {
                    return "( 1 , 0 )";
                }

                // Par défaut
                return "( true , false )";
            }
            catch
            {
                return "( true , false )";
            }
        }

        // Fonction pour détecter le format suggéré selon la valeur trouvée dans Excel
        private string GetBooleanFormatSuggestion(object value)
        {
            if (value == null)
                return "( true , false )";

            try
            {
                string valStr = value.ToString().Trim().ToLower();

                // Si la valeur ressemble à "vrai" ou "faux" (même partiellement)
                if (
                    valStr.Contains("vrai")
                    || valStr.Contains("faux")
                    || valStr == "v"
                    || valStr == "f"
                )
                {
                    return "( vrai , faux )";
                }

                // Si la valeur est numérique (1, 0, ou autre nombre)
                if (int.TryParse(valStr, out int intValue))
                {
                    // Si c'est 1 ou 0, suggérer le format numérique
                    if (intValue == 1 || intValue == 0)
                    {
                        return "( 1 , 0 )";
                    }
                }

                // Par défaut, suggérer true/false
                return "( true , false )";
            }
            catch
            {
                return "( true , false )";
            }
        }

        // Fonction utilitaire pour convertir une valeur en booléen (accepte true/false, vrai/faux, 1/0)
        private bool TryParseBoolean(object value, out bool result)
        {
            result = false;

            if (value == null)
                return false;

            try
            {
                // Essayer d'abord avec bool.TryParse (pour true/false)
                if (bool.TryParse(value.ToString(), out result))
                    return true;

                // Convertir en chaîne en minuscules pour la comparaison
                string valStr = value.ToString().Trim().ToLower();

                // Vérifier les valeurs numériques (1/0)
                if (int.TryParse(valStr, out int intValue))
                {
                    if (intValue == 1)
                    {
                        result = true;
                        return true;
                    }
                    if (intValue == 0)
                    {
                        result = false;
                        return true;
                    }
                }

                // Vérifier les valeurs en français (vrai/faux)
                if (valStr == "vrai")
                {
                    result = true;
                    return true;
                }
                if (valStr == "faux")
                {
                    result = false;
                    return true;
                }

                // Vérifier les valeurs en anglais (true/false)
                if (valStr == "true")
                {
                    result = true;
                    return true;
                }
                if (valStr == "false")
                {
                    result = false;
                    return true;
                }

                return false;
            }
            catch
            {
                return false;
            }
        }

        // Fonction pour convertir les valeurs selon le type
        private object ConvertValue(object value, string type)
        {
            if (value == null)
                return DBNull.Value;

            try
            {
                switch (type.ToLower())
                {
                    case "string":
                        return value.ToString();
                    case "number":
                    case "int":
                        if (int.TryParse(value.ToString(), out int intResult))
                            return intResult;
                        return value.ToString(); // Retourner la valeur originale si conversion échoue
                    case "double":
                    case "decimal":
                        if (double.TryParse(value.ToString(), out double doubleResult))
                            return doubleResult;
                        return value.ToString(); // Retourner la valeur originale si conversion échoue
                    case "date":
                        return ConvertExcelDateToDateTimeSafe(value);
                    case "bool":
                    case "boolean":
                        if (TryParseBoolean(value, out bool boolResult))
                            return boolResult;
                        return value.ToString(); // Retourner la valeur originale si conversion échoue
                    default:
                        return value.ToString();
                }
            }
            catch
            {
                return value.ToString(); // En cas d'erreur, retourner la valeur originale
            }
        }

        // Fonction pour convertir les dates Excel (format numérique) en DateTime - Version safe qui ne lève pas d'exception
        private object ConvertExcelDateToDateTimeSafe(object value)
        {
            try
            {
                // Si c'est déjà une DateTime, la retourner directement
                if (value is DateTime)
                    return value;

                // Si c'est un double/int (format série Excel), le convertir
                if (value is double || value is int)
                {
                    double excelDate = Convert.ToDouble(value);
                    // Vérifier si c'est une date Excel valide (entre 1 et ~2958465)
                    if (excelDate >= 1 && excelDate <= 2958465)
                    {
                        return DateTime.FromOADate(excelDate);
                    }
                }

                // Si c'est une chaîne
                if (value is string)
                {
                    string stringValue = value.ToString().Trim();

                    // Essayer de parser comme nombre d'abord
                    if (double.TryParse(stringValue, out double numericValue))
                    {
                        // Vérifier si c'est une date Excel valide (entre 1 et ~2958465)
                        if (numericValue >= 1 && numericValue <= 2958465)
                        {
                            return DateTime.FromOADate(numericValue);
                        }
                    }

                    // Si ce n'est pas un nombre, essayer de parser comme date normale
                    if (DateTime.TryParse(stringValue, out DateTime dateValue))
                    {
                        return dateValue;
                    }
                }

                // Si aucune conversion n'a réussi, retourner la valeur originale
                return value;
            }
            catch
            {
                // En cas d'erreur, retourner la valeur originale
                return value;
            }
        }

        // Fonction pour valider si une valeur peut être convertie en date Excel
        private bool IsValidExcelDate(object value)
        {
            try
            {
                // Si c'est déjà une DateTime, c'est valide
                if (value is DateTime)
                    return true;

                // Si c'est un double/int (format série Excel)
                if (value is double || value is int)
                {
                    double excelDate = Convert.ToDouble(value);
                    // Vérifier si c'est une date Excel valide (entre 1 et ~2958465)
                    return excelDate >= 1 && excelDate <= 2958465;
                }

                // Si c'est une chaîne
                if (value is string)
                {
                    string stringValue = value.ToString().Trim();

                    // Chaîne vide -> invalide
                    if (string.IsNullOrWhiteSpace(stringValue))
                        return false;

                    // Si la chaîne est un nombre, appliquer la règle numérique stricte
                    if (double.TryParse(stringValue, out double numericValue))
                    {
                        if (numericValue < 1 || numericValue > 2958465)
                            return false;

                        // Rejeter tous les nombres courts 1..99 (ex: "12", "13")
                        if (numericValue >= 1 && numericValue <= 99)
                            return false;

                        return true;
                    }

                    // N'accepter que des formats avec année sur 4 chiffres
                    string[] dateFormats =
                    {
                        "d/M/yyyy",
                        "dd/MM/yyyy",
                        "d/MM/yyyy",
                        "dd/M/yyyy",
                        "M/d/yyyy",
                        "MM/dd/yyyy",
                        "M/dd/yyyy",
                        "MM/d/yyyy",
                        "yyyy-MM-dd",
                        "dd-MM-yyyy",
                        "MM-dd-yyyy",
                        "d.M.yyyy",
                        "dd.MM.yyyy",
                        "d.MM.yyyy",
                        "dd.M.yyyy",
                    };

                    return DateTime.TryParseExact(
                        stringValue,
                        dateFormats,
                        System.Globalization.CultureInfo.InvariantCulture,
                        System.Globalization.DateTimeStyles.None,
                        out _
                    );
                }

                // Autres types -> tenter via ToString puis formats stricts
                string str = value?.ToString();
                if (string.IsNullOrWhiteSpace(str))
                    return false;

                string[] strictFormats =
                {
                    "d/M/yyyy",
                    "dd/MM/yyyy",
                    "d/MM/yyyy",
                    "dd/M/yyyy",
                    "M/d/yyyy",
                    "MM/dd/yyyy",
                    "M/dd/yyyy",
                    "MM/d/yyyy",
                    "yyyy-MM-dd",
                    "dd-MM-yyyy",
                    "MM-dd-yyyy",
                    "d.M.yyyy",
                    "dd.MM.yyyy",
                    "d.MM.yyyy",
                    "dd.M.yyyy",
                };

                return DateTime.TryParseExact(
                    str,
                    strictFormats,
                    System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None,
                    out _
                );
            }
            catch
            {
                return false;
            }
        }

        // Événement pour désélectionner automatiquement la première ligne
        private void GridView1_FocusedRowChanged(
            object sender,
            DevExpress.XtraGrid.Views.Base.FocusedRowChangedEventArgs e
        )
        {
            try
            {
                // Si une ligne est sélectionnée (même la première), la désélectionner
                if (e.FocusedRowHandle >= 0)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"Désélection de la ligne {e.FocusedRowHandle}"
                    );

                    // Désélectionner immédiatement
                    gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;

                    // Alternative: désélectionner après un court délai
                    Timer deselectTimer = new Timer();
                    deselectTimer.Interval = 50; // 50ms de délai
                    deselectTimer.Tick += (s, args) =>
                    {
                        deselectTimer.Stop();
                        gridView1.FocusedRowHandle = DevExpress
                            .XtraGrid
                            .GridControl
                            .InvalidRowHandle;
                        System.Diagnostics.Debug.WriteLine("Désélection effectuée après délai");
                    };
                    deselectTimer.Start();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur lors de la désélection: {ex.Message}");
            }
        }

        // Événement pour désélectionner lors des clics sur les lignes
        private void GridView1_RowClick(
            object sender,
            DevExpress.XtraGrid.Views.Grid.RowClickEventArgs e
        )
        {
            try
            {
                System.Diagnostics.Debug.WriteLine($"Clic sur la ligne {e.RowHandle}");

                // Désélectionner immédiatement après le clic
                Timer clickDeselectTimer = new Timer();
                clickDeselectTimer.Interval = 100; // 100ms de délai
                clickDeselectTimer.Tick += (s, args) =>
                {
                    clickDeselectTimer.Stop();
                    gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;
                    System.Diagnostics.Debug.WriteLine("Désélection après clic effectuée");
                };
                clickDeselectTimer.Start();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de la désélection après clic: {ex.Message}"
                );
            }
        }

        // Suspendre la désélection pendant que l'éditeur de cellule est affiché
        private void GridView1_ShownEditor(object sender, EventArgs e)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== ÉDITION: suspension de la désélection ===");
                gridView1.FocusedRowChanged -= GridView1_FocusedRowChanged;
                gridView1.RowClick -= GridView1_RowClick;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur ShownEditor: {ex.Message}");
            }
        }

        // Restaurer la logique de désélection une fois l'édition terminée
        private void GridView1_HiddenEditor(object sender, EventArgs e)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== ÉDITION: reprise de la désélection ===");
                gridView1.FocusedRowChanged += GridView1_FocusedRowChanged;
                gridView1.RowClick += GridView1_RowClick;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur HiddenEditor: {ex.Message}");
            }
        }

        // Méthode pour forcer la désélection de toutes les lignes
        private void DeselectAllRows()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== DÉSÉLECTION FORCÉE ===");

                // Méthode 1: Désélectionner via FocusedRowHandle
                gridView1.FocusedRowHandle = DevExpress.XtraGrid.GridControl.InvalidRowHandle;

                // Méthode 2: Désélectionner via ClearSelection
                gridView1.ClearSelection();

                // Méthode 3: Forcer le redessinage
                gridView1.RefreshData();

                System.Diagnostics.Debug.WriteLine("✅ Toutes les lignes désélectionnées");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de la désélection forcée: {ex.Message}"
                );
            }
        }

        // Méthode de débogage pour afficher les résultats de validation
        private void DebugValidationResults(DataTable dataTable, List<ColumnConfig> columns)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== DÉBOGAGE VALIDATION ===");

                // Afficher la configuration des colonnes
                System.Diagnostics.Debug.WriteLine("Configuration des colonnes:");
                for (int i = 0; i < columns.Count; i++)
                {
                    var col = columns[i];
                    System.Diagnostics.Debug.WriteLine(
                        $"  Colonne {i}: '{col.Name}', Type='{col.Type}', Nullable='{col.Nullable}'"
                    );
                }

                // Afficher les données et leur validation
                System.Diagnostics.Debug.WriteLine("Données et validation:");
                for (int rowIndex = 0; rowIndex < dataTable.Rows.Count; rowIndex++)
                {
                    System.Diagnostics.Debug.WriteLine($"  Ligne {rowIndex}:");
                    for (
                        int colIndex = 0;
                        colIndex < Math.Min(columns.Count, dataTable.Columns.Count);
                        colIndex++
                    )
                    {
                        var cellValue = dataTable.Rows[rowIndex][colIndex];
                        var column = columns[colIndex];
                        var errorReason = GetValidationError(cellValue, column);

                        System.Diagnostics.Debug.WriteLine(
                            $"    Colonne {colIndex} ('{column.Name}'): Value='{cellValue}', Error='{errorReason}'"
                        );
                    }
                }

                System.Diagnostics.Debug.WriteLine(
                    $"Total cellules invalides détectées: {_invalidCells.Count}"
                );
                foreach (var cell in _invalidCells)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"  - Row={cell.RowIndex}, Col={cell.ColumnIndex}, Name='{cell.ColumnName}', Value='{cell.CellValue}', Error='{cell.ErrorReason}'"
                    );
                }

                System.Diagnostics.Debug.WriteLine("=== FIN DÉBOGAGE VALIDATION ===");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur débogage validation: {ex.Message}");
            }
        }

        // Fonction pour valider les données et colorer les cellules non compatibles
        private void ValidateDataAndColorColumns(DataTable dataTable, List<ColumnConfig> columns)
        {
            try
            {
                // Parcourir chaque colonne configurée
                for (
                    int colIndex = 0;
                    colIndex < columns.Count && colIndex < dataTable.Columns.Count;
                    colIndex++
                )
                {
                    var column = columns[colIndex];

                    // Parcourir toutes les lignes de cette colonne
                    for (int rowIndex = 0; rowIndex < dataTable.Rows.Count; rowIndex++)
                    {
                        var cellValue = dataTable.Rows[rowIndex][colIndex];

                        // Vérifier les conditions de validation pour cette cellule
                        string errorReason = GetValidationError(cellValue, column);
                        if (!string.IsNullOrEmpty(errorReason))
                        {
                            // Stocker cette cellule invalide avec les détails
                            _invalidCells.Add(
                                new InvalidCell
                                {
                                    RowIndex = rowIndex,
                                    ColumnIndex = colIndex,
                                    ColumnName = column.Name,
                                    CellValue = cellValue?.ToString() ?? "NULL",
                                    ErrorReason = errorReason,
                                }
                            );
                        }
                    }
                }

                // Détecter les lignes dupliquées après la validation des cellules
                DetectDuplicateRows(dataTable, columns);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de la validation des données : {ex.Message}",
                    "Erreur de validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
            }
        }

        // Fonction pour vérifier si une donnée est valide selon les conditions XML
        private bool IsDataValid(object cellValue, ColumnConfig column)
        {
            // Vérifier si la valeur est nulle
            bool isNull =
                cellValue == null
                || cellValue == DBNull.Value
                || (cellValue is string && string.IsNullOrWhiteSpace(cellValue.ToString()));

            // Si la colonne ne peut pas être nulle et que la valeur est nulle
            if (column.Nullable == "not null" && isNull)
            {
                return false;
            }

            // Si la valeur n'est pas nulle, vérifier le type
            if (!isNull)
            {
                if (!IsTypeValid(cellValue, column.Type))
                {
                    return false;
                }

                // Validation de maxlength pour les chaînes de caractères
                if (column.MaxLength.HasValue && cellValue is string strValue)
                {
                    if (strValue.Length > column.MaxLength.Value)
                    {
                        return false;
                    }
                }
            }

            return true; // Valeur nulle autorisée
        }

        // Fonction pour obtenir la raison de l'erreur de validation
        private string GetValidationError(object cellValue, ColumnConfig column)
        {
            // Debug: afficher la valeur et le type
            System.Diagnostics.Debug.WriteLine(
                $"Validation: Column={column.Name}, Value='{cellValue}', Type={cellValue?.GetType().Name}, Nullable={column.Nullable}"
            );

            // Vérifier si la valeur est nulle
            bool isNull =
                cellValue == null
                || cellValue == DBNull.Value
                || (cellValue is string && string.IsNullOrWhiteSpace(cellValue.ToString()));

            System.Diagnostics.Debug.WriteLine($"isNull={isNull}");

            // Vérifier si la colonne peut être nulle
            // Si la colonne est nullable, les cellules vides sont autorisées
            if (isNull)
            {
                // Si la colonne ne peut pas être nulle et que la valeur est nulle
                if (column.Nullable == "not null")
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"ERREUR DÉTECTÉE: {column.Name} est vide - La colonne ne peut pas être nulle"
                    );
                    return $"Cellule vide détectée - La colonne '{column.Name}' ne peut pas être nulle";
                }
                // Si la colonne est nullable, les cellules vides sont autorisées
                return null; // Pas d'erreur pour les cellules vides si la colonne est nullable
            }

            // Si la valeur n'est pas nulle, vérifier le type
            string typeError = GetTypeValidationError(cellValue, column.Type, column);
            if (!string.IsNullOrEmpty(typeError))
            {
                return typeError;
            }

            // Validation spéciale pour les colonnes email (détection automatique par nom)
            if (IsEmailColumn(column.Name) && !IsValidEmail(cellValue?.ToString()))
            {
                return $"Format email invalide détecté automatiquement pour la colonne '{column.Name}': '{cellValue}'";
            }

            // Validation de maxlength pour les chaînes de caractères
            if (column.MaxLength.HasValue && cellValue is string strValue)
            {
                if (strValue.Length > column.MaxLength.Value)
                {
                    return $"Contrainte: Longueur maximale '{column.MaxLength.Value}' caractères attendue, valeur reçue de '{strValue.Length}' caractères: '{strValue}'";
                }
            }

            return string.Empty; // Pas d'erreur
        }

        // Fonction pour obtenir l'erreur de type
        private string GetTypeValidationError(
            object value,
            string expectedType,
            ColumnConfig column = null
        )
        {
            try
            {
                switch (expectedType.ToLower())
                {
                    case "string":
                        return value is string
                            ? string.Empty
                            : $"Contrainte: Type 'string' attendu, valeur reçue: '{value}'";
                    case "email":
                        return IsValidEmail(value?.ToString())
                            ? string.Empty
                            : $"Contrainte: Format email valide attendu, valeur reçue: '{value}'";
                    case "number":
                    case "int":
                        return int.TryParse(value.ToString(), out _)
                            ? string.Empty
                            : $"Contrainte: Type 'number' attendu, valeur reçue: '{value}'";
                    case "double":
                    case "decimal":
                        return double.TryParse(value.ToString(), out _)
                            ? string.Empty
                            : $"Contrainte: Type 'double' attendu, valeur reçue: '{value}'";
                    case "date":
                        return IsValidExcelDate(value)
                            ? string.Empty
                            : $"Contrainte: Type 'date' attendu, valeur reçue: '{value}'";
                    case "bool":
                    case "boolean":
                        if (TryParseBoolean(value, out _))
                            return string.Empty;

                        // Détecter le format utilisé dans la colonne si on a accès au DataTable
                        string formatSuggestion = "( true , false )";
                        if (
                            _currentDataTable != null
                            && column != null
                            && _lastColumnsConfig != null
                        )
                        {
                            // Trouver l'index de la colonne dans le DataTable
                            int columnIndex = _lastColumnsConfig.IndexOf(column);
                            if (columnIndex >= 0 && columnIndex < _currentDataTable.Columns.Count)
                            {
                                formatSuggestion = DetectBooleanFormatInColumn(
                                    _currentDataTable,
                                    columnIndex,
                                    column.Name
                                );
                            }
                        }
                        else
                        {
                            // Fallback : utiliser la suggestion basée sur la valeur
                            formatSuggestion = GetBooleanFormatSuggestion(value);
                        }

                        return $"Contrainte: Type 'bool' attendu {formatSuggestion}";
                    default:
                        return string.Empty; // Type inconnu, on accepte
                }
            }
            catch
            {
                return $"Erreur de conversion pour la valeur: '{value}'";
            }
        }

        // Fonction pour valider le format d'un email
        private bool IsValidEmail(string email)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(email))
                    return false;

                // Validation basique du format email
                // Doit contenir @ et au moins un point après @
                if (!email.Contains("@"))
                    return false;

                string[] parts = email.Split('@');
                if (parts.Length != 2)
                    return false;

                string localPart = parts[0];
                string domainPart = parts[1];

                // Vérifier que la partie locale n'est pas vide
                if (string.IsNullOrWhiteSpace(localPart))
                    return false;

                // Vérifier que le domaine contient au moins un point
                if (!domainPart.Contains("."))
                    return false;

                // Vérifier que le domaine se termine par au moins 2 caractères
                if (domainPart.Length < 3)
                    return false;

                // Vérifier qu'il n'y a pas d'espaces
                if (email.Contains(" "))
                    return false;

                // Validation plus stricte avec regex (optionnel)
                var emailRegex = new System.Text.RegularExpressions.Regex(
                    @"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
                );

                bool isValid = emailRegex.IsMatch(email);

                return isValid;
            }
            catch
            {
                return false;
            }
        }

        // Fonction pour détecter si une colonne est une colonne email basée sur son nom
        // Fonction pour vérifier si une colonne est booléenne
        private bool IsBooleanColumn(
            string columnName,
            System.Collections.Generic.IList<ColumnConfig> columns
        )
        {
            if (columns == null || string.IsNullOrEmpty(columnName))
                return false;

            var column = columns.FirstOrDefault(c => c.Name == columnName);
            if (column == null)
                return false;

            string type = column.Type?.ToLower() ?? "";
            return type == "bool" || type == "boolean";
        }

        private bool IsEmailColumn(string columnName)
        {
            if (string.IsNullOrWhiteSpace(columnName))
                return false;

            string lowerName = columnName.ToLower();

            // Mots-clés qui indiquent clairement une colonne email
            string[] emailKeywords = { "email", "e-mail", "mail", "courriel" };

            // Mots-clés qui peuvent être ambigus (adresse peut être postale ou email)
            string[] ambiguousKeywords = { "adresse" };

            // Vérifier d'abord les mots-clés clairs
            foreach (string keyword in emailKeywords)
            {
                if (lowerName.Contains(keyword))
                    return true;
            }

            // Pour les mots-clés ambigus, vérifier le contexte
            foreach (string keyword in ambiguousKeywords)
            {
                if (lowerName.Contains(keyword))
                {
                    // Si c'est "adresse" seul, on ne l'assume pas comme email
                    // Seulement si c'est "adresse_email", "email_adresse", etc.
                    if (lowerName == "adresse")
                        return false;

                    // Vérifier si c'est combiné avec des mots-clés email
                    if (
                        lowerName.Contains("email")
                        || lowerName.Contains("mail")
                        || lowerName.Contains("courriel")
                    )
                        return true;
                }
            }

            return false;
        }

        // Fonction pour vérifier si le type de la valeur correspond au type attendu
        private bool IsTypeValid(object value, string expectedType)
        {
            try
            {
                switch (expectedType.ToLower())
                {
                    case "string":
                        return value is string;
                    case "email":
                        return IsValidEmail(value?.ToString());
                    case "number":
                    case "int":
                        return int.TryParse(value.ToString(), out _);
                    case "double":
                    case "decimal":
                        return double.TryParse(value.ToString(), out _);
                    case "date":
                        return IsValidExcelDate(value);
                    case "bool":
                    case "boolean":
                        return TryParseBoolean(value, out _);
                    default:
                        return true; // Type inconnu, on accepte
                }
            }
            catch
            {
                return false;
            }
        }

        // MÉTHODE UNIQUE : Événement pour colorer UNIQUEMENT les cellules invalides et les lignes dupliquées
        private void GridView1_RowCellStyle(
            object sender,
            DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e
        )
        {
            try
            {
                int rowIndex = e.RowHandle;
                bool isInvalidCell = false;
                bool isDuplicateRow = false;

                // Vérifier si cette cellule spécifique est dans la liste des cellules invalides
                var invalidCell = _invalidCells.FirstOrDefault(c =>
                    c.RowIndex == rowIndex && c.ColumnIndex == e.Column.AbsoluteIndex
                );

                // Si pas trouvé avec les indices, essayer avec le nom de colonne
                if (invalidCell == null)
                {
                    invalidCell = _invalidCells.FirstOrDefault(c =>
                        c.RowIndex == rowIndex && c.ColumnName == e.Column.Caption
                    );
                }

                if (invalidCell != null)
                {
                    isInvalidCell = true;
                }

                // Vérifier les différents types de doublons
                var fullRowDuplicate = _duplicateRows.FirstOrDefault(d =>
                    d.RowIndex == rowIndex && d.Type == DuplicateType.FullRow
                );

                // Vérifier si cette cellule spécifique a une valeur dupliquée dans sa colonne
                var columnValueDuplicate = _duplicateRows.FirstOrDefault(d =>
                    d.RowIndex == rowIndex
                    && d.Type == DuplicateType.ColumnValue
                    && (d.ColumnName == e.Column.Caption || d.ColumnName == e.Column.FieldName)
                );

                // Appliquer le style selon la priorité : cellule invalide > ligne complète dupliquée > valeur de colonne dupliquée
                if (isInvalidCell)
                {
                    // Appliquer le style SEULEMENT à cette cellule spécifique
                    e.Appearance.BackColor = Color.LightCoral; // Rouge plus doux
                    e.Appearance.ForeColor = Color.DarkRed; // Texte rouge foncé pour meilleur contraste
                    e.Appearance.Font = new Font(e.Appearance.Font, FontStyle.Bold); // Texte en gras
                }
                else if (fullRowDuplicate != null)
                {
                    // Ligne complète dupliquée : colorer toute la ligne en orange/jaune
                    e.Appearance.BackColor = Color.LightYellow; // Jaune clair pour les lignes complètes dupliquées
                    e.Appearance.ForeColor = Color.DarkOrange; // Texte orange foncé
                    e.Appearance.Font = new Font(e.Appearance.Font, FontStyle.Bold); // Texte en gras
                }
                else if (columnValueDuplicate != null)
                {
                    // Valeur de colonne dupliquée : colorer SEULEMENT cette cellule en rose
                    // (pour TOUTES les colonnes, indépendamment de checkDuplication)
                    e.Appearance.BackColor = Color.LightPink; // Rose clair pour les valeurs de colonne dupliquées
                    e.Appearance.ForeColor = Color.DarkMagenta; // Texte magenta foncé
                    e.Appearance.Font = new Font(e.Appearance.Font, FontStyle.Bold); // Texte en gras
                }
                else
                {
                    // S'assurer que les cellules valides ont un fond normal
                    e.Appearance.BackColor = Color.White;
                    e.Appearance.ForeColor = Color.Black;
                    e.Appearance.Font = new Font(e.Appearance.Font, FontStyle.Regular);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur RowCellStyle: {ex.Message}");
            }
        }

        // Fonction pour détecter les lignes dupliquées
        private void DetectDuplicateRows(DataTable dataTable, List<ColumnConfig> columns)
        {
            try
            {
                // Vider la liste précédente
                _duplicateRows.Clear();

                if (
                    dataTable == null
                    || dataTable.Rows.Count == 0
                    || columns == null
                    || columns.Count == 0
                )
                {
                    return;
                }

                // Dictionnaire pour stocker les clés de lignes et leurs indices
                Dictionary<string, List<int>> rowKeys = new Dictionary<string, List<int>>(
                    StringComparer.OrdinalIgnoreCase
                );

                // Filtrer les colonnes à utiliser pour la détection des doublons de valeurs individuelles
                // Seulement les colonnes avec checkDuplication="true"
                var columnsForDuplicateCheck = columns
                    .Where((col, idx) => col.CheckDuplication && idx < dataTable.Columns.Count)
                    .ToList();

                // ===== 1. DÉTECTION DES LIGNES COMPLÈTES DUPLIQUÉES =====
                // Pour les lignes complètes, on utilise TOUTES les colonnes (pas seulement celles avec checkDuplication="true")
                Dictionary<string, List<int>> fullRowKeys = new Dictionary<string, List<int>>(
                    StringComparer.OrdinalIgnoreCase
                );

                // Parcourir toutes les lignes pour construire les clés complètes basées sur TOUTES les colonnes
                for (int rowIndex = 0; rowIndex < dataTable.Rows.Count; rowIndex++)
                {
                    // Construire une clé unique basée sur TOUTES les colonnes
                    StringBuilder rowKeyBuilder = new StringBuilder();
                    bool hasData = false;
                    bool isFirstColumn = true;

                    // Utiliser TOUTES les colonnes pour la détection de ligne complète
                    foreach (var column in columns)
                    {
                        // Trouver l'index de la colonne dans le DataTable
                        int colIndex = columns.IndexOf(column);
                        if (colIndex < 0 || colIndex >= dataTable.Columns.Count)
                            continue;

                        object cellValue = dataTable.Rows[rowIndex][colIndex];
                        string valueStr = NormalizeValueForDuplicateCheck(cellValue, column.Type);

                        if (
                            cellValue != null
                            && cellValue != DBNull.Value
                            && !string.IsNullOrWhiteSpace(valueStr)
                            && valueStr != "NULL"
                        )
                        {
                            hasData = true;
                        }

                        if (!isFirstColumn)
                        {
                            rowKeyBuilder.Append("|"); // Séparateur
                        }
                        rowKeyBuilder.Append(valueStr);
                        isFirstColumn = false;
                    }

                    // Ignorer les lignes complètement vides
                    if (!hasData)
                    {
                        continue;
                    }

                    string fullRowKey = rowKeyBuilder.ToString();

                    // Ajouter l'index de la ligne à la liste des lignes avec cette clé
                    if (!fullRowKeys.ContainsKey(fullRowKey))
                    {
                        fullRowKeys[fullRowKey] = new List<int>();
                    }
                    fullRowKeys[fullRowKey].Add(rowIndex);
                }

                // Identifier les lignes complètes dupliquées
                foreach (var kvp in fullRowKeys)
                {
                    if (kvp.Value.Count > 1)
                    {
                        // Il y a des lignes complètes dupliquées
                        foreach (int rowIndex in kvp.Value)
                        {
                            List<int> otherDuplicates = kvp
                                .Value.Where(idx => idx != rowIndex)
                                .ToList();

                            string duplicateInfo =
                                $"Ligne complète dupliquée (identique aux lignes: {string.Join(", ", otherDuplicates.Select(idx => idx + 1))})";

                            _duplicateRows.Add(
                                new DuplicateRow
                                {
                                    RowIndex = rowIndex,
                                    RowKey = kvp.Key,
                                    DuplicateRowIndices = otherDuplicates,
                                    DuplicateInfo = duplicateInfo,
                                    Type = DuplicateType.FullRow,
                                    ColumnName = null,
                                }
                            );
                        }
                    }
                }

                // ===== 2. DÉTECTION DES VALEURS DUPLIQUÉES DANS CHAQUE COLONNE =====
                // Détecter les doublons sur chaque colonne individuellement
                // UNIQUEMENT pour les colonnes avec checkDuplication="true"
                foreach (var column in columnsForDuplicateCheck)
                {
                    // Trouver l'index de la colonne dans le DataTable
                    int colIndex = columns.IndexOf(column);
                    if (colIndex < 0 || colIndex >= dataTable.Columns.Count)
                        continue;

                    // Dictionnaire pour stocker les valeurs de cette colonne et leurs indices de ligne
                    Dictionary<string, List<int>> columnValueRows = new Dictionary<
                        string,
                        List<int>
                    >(StringComparer.OrdinalIgnoreCase);

                    // Parcourir toutes les lignes pour cette colonne
                    for (int rowIndex = 0; rowIndex < dataTable.Rows.Count; rowIndex++)
                    {
                        object cellValue = dataTable.Rows[rowIndex][colIndex];

                        // Ignorer les valeurs nulles ou vides
                        if (cellValue == null || cellValue == DBNull.Value)
                            continue;

                        // Normaliser la valeur pour la comparaison
                        string valueStr = NormalizeValueForDuplicateCheck(cellValue, column.Type);

                        // Ignorer les valeurs vides après normalisation
                        if (string.IsNullOrWhiteSpace(valueStr) || valueStr == "NULL")
                            continue;

                        // Ajouter l'index de la ligne à la liste des lignes avec cette valeur
                        if (!columnValueRows.ContainsKey(valueStr))
                        {
                            columnValueRows[valueStr] = new List<int>();
                        }
                        columnValueRows[valueStr].Add(rowIndex);
                    }

                    // Identifier les doublons pour cette colonne (valeurs avec plus d'une ligne)
                    foreach (var kvp in columnValueRows)
                    {
                        if (kvp.Value.Count > 1)
                        {
                            // Il y a des doublons pour cette valeur dans cette colonne
                            foreach (int rowIndex in kvp.Value)
                            {
                                // Créer une liste des autres indices dupliqués (sans l'index actuel)
                                List<int> otherDuplicates = kvp
                                    .Value.Where(idx => idx != rowIndex)
                                    .ToList();

                                // Construire le message d'information avec le nom de la colonne
                                string duplicateInfo =
                                    $"Valeur dupliquée dans la colonne '{column.Name}' (identique aux lignes: {string.Join(", ", otherDuplicates.Select(idx => idx + 1))})";

                                // Vérifier si cette ligne n'est pas déjà dans la liste des doublons de type FullRow
                                // (une ligne complète dupliquée a priorité sur une valeur de colonne dupliquée)
                                bool isFullRowDuplicate = _duplicateRows.Any(d =>
                                    d.RowIndex == rowIndex && d.Type == DuplicateType.FullRow
                                );

                                // Vérifier si cette valeur de colonne n'est pas déjà dans la liste
                                bool isColumnValueDuplicate = _duplicateRows.Any(d =>
                                    d.RowIndex == rowIndex
                                    && d.Type == DuplicateType.ColumnValue
                                    && d.ColumnName == column.Name
                                    && d.RowKey == $"{column.Name}:{kvp.Key}"
                                );

                                // Ajouter seulement si ce n'est pas déjà une ligne complète dupliquée
                                if (!isFullRowDuplicate && !isColumnValueDuplicate)
                                {
                                    _duplicateRows.Add(
                                        new DuplicateRow
                                        {
                                            RowIndex = rowIndex,
                                            RowKey = $"{column.Name}:{kvp.Key}",
                                            DuplicateRowIndices = otherDuplicates,
                                            DuplicateInfo = duplicateInfo,
                                            Type = DuplicateType.ColumnValue,
                                            ColumnName = column.Name,
                                        }
                                    );
                                }
                            }
                        }
                    }
                }

                System.Diagnostics.Debug.WriteLine(
                    $"✅ {_duplicateRows.Count} ligne(s) dupliquée(s) détectée(s)"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de la détection des doublons: {ex.Message}"
                );
            }
        }

        // Normalise une valeur pour la détection des doublons
        // Applique le trim, la normalisation de casse, etc.
        private string NormalizeValueForDuplicateCheck(object value, string columnType)
        {
            if (value == null || value == DBNull.Value)
            {
                return "NULL";
            }

            string valueStr = value.ToString();

            // Pour les types string, appliquer la normalisation
            if (columnType?.ToLower() == "string")
            {
                // Trim des espaces en début et fin
                valueStr = valueStr.Trim();

                // Normaliser les espaces multiples en un seul espace
                valueStr = System.Text.RegularExpressions.Regex.Replace(valueStr, @"\s+", " ");

                // Convertir en minuscules pour la comparaison (insensible à la casse)
                valueStr = valueStr.ToLowerInvariant();
            }
            else if (
                columnType?.ToLower() == "number"
                || columnType?.ToLower() == "decimal"
                || columnType?.ToLower() == "double"
            )
            {
                // Pour les nombres, normaliser les décimales (supprimer les zéros non significatifs)
                if (
                    double.TryParse(
                        valueStr,
                        System.Globalization.NumberStyles.Any,
                        System.Globalization.CultureInfo.InvariantCulture,
                        out double numValue
                    )
                )
                {
                    valueStr = numValue.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
            }
            else if (columnType?.ToLower() == "date")
            {
                // Pour les dates, normaliser le format
                if (DateTime.TryParse(valueStr, out DateTime dateValue))
                {
                    valueStr = dateValue.ToString(
                        "yyyy-MM-dd",
                        System.Globalization.CultureInfo.InvariantCulture
                    );
                }
            }
            else if (columnType?.ToLower() == "bool")
            {
                // Pour les booléens, normaliser (true/false, 1/0, oui/non, etc.)
                valueStr = valueStr.Trim().ToLowerInvariant();
                if (
                    valueStr == "1"
                    || valueStr == "true"
                    || valueStr == "oui"
                    || valueStr == "yes"
                    || valueStr == "o"
                )
                {
                    valueStr = "true";
                }
                else if (
                    valueStr == "0"
                    || valueStr == "false"
                    || valueStr == "non"
                    || valueStr == "no"
                    || valueStr == "n"
                )
                {
                    valueStr = "false";
                }
            }

            return string.IsNullOrWhiteSpace(valueStr) ? "NULL" : valueStr;
        }

        // Méthode pour ajuster la taille de la grille et optimiser l'affichage
        private void AdjustGridSize()
        {
            try
            {
                // Forcer la grille à utiliser tout l'espace disponible
                gridControl1.Dock = DockStyle.Fill;

                // Ajuster la hauteur des lignes pour un meilleur affichage
                gridView1.RowHeight = 25;

                // Désactiver l'ajustement automatique pour permettre le scroll horizontal
                gridView1.OptionsView.ColumnAutoWidth = false;

                // Assurer que le scroll horizontal est toujours visible
                gridView1.HorzScrollVisibility = DevExpress
                    .XtraGrid
                    .Views
                    .Base
                    .ScrollVisibility
                    .Always;

                // Ajuster les largeurs des colonnes avec des largeurs minimales appropriées
                AdjustColumnWidths();

                // Forcer le redessinage
                gridControl1.Refresh();
                gridView1.RefreshData();

                System.Diagnostics.Debug.WriteLine(
                    "✅ Taille de la grille ajustée avec scroll horizontal activé"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'ajustement de la taille: {ex.Message}"
                );
            }
        }

        // Méthode pour ajuster la largeur des colonnes avec des largeurs minimales appropriées
        // Permet le scroll horizontal en définissant des largeurs suffisantes pour chaque colonne
        private void AdjustColumnWidths()
        {
            try
            {
                if (gridView1.Columns.Count == 0)
                    return;

                // Ajuster chaque colonne avec une largeur minimale appropriée
                foreach (DevExpress.XtraGrid.Columns.GridColumn column in gridView1.Columns)
                {
                    int columnWidth = 100; // Largeur par défaut

                    // Définir des largeurs minimales appropriées selon le type de contenu
                    if (column.FieldName.ToLower().Contains("date"))
                    {
                        columnWidth = 130; // Largeur suffisante pour afficher les dates
                    }
                    else if (column.FieldName.ToLower().Contains("email"))
                    {
                        columnWidth = 200; // Largeur suffisante pour les emails complets
                    }
                    else if (column.FieldName.ToLower().Contains("adresse"))
                    {
                        columnWidth = 180; // Largeur suffisante pour les adresses
                    }
                    else if (
                        column.FieldName.ToLower().Contains("nom")
                        || column.FieldName.ToLower().Contains("prenom")
                    )
                    {
                        columnWidth = 120; // Largeur suffisante pour les noms/prénoms
                    }
                    else if (
                        column.FieldName.ToLower().Contains("age")
                        || column.FieldName.ToLower().Contains("nombre")
                        || column.FieldName.ToLower().Contains("taux")
                    )
                    {
                        columnWidth = 80; // Largeur suffisante pour les nombres courts
                    }
                    else if (
                        column.FieldName.ToLower().Contains("salaire")
                        || column.FieldName.ToLower().Contains("montant")
                    )
                    {
                        columnWidth = 120; // Largeur suffisante pour les montants
                    }
                    else if (
                        column.FieldName.ToLower().Contains("telep")
                        || column.FieldName.ToLower().Contains("telephone")
                    )
                    {
                        columnWidth = 130; // Largeur suffisante pour les numéros de téléphone
                    }
                    else if (column.FieldName.ToLower().Contains("site_web"))
                    {
                        columnWidth = 200; // Largeur suffisante pour les URLs
                    }
                    else if (column.FieldName.ToLower().Contains("code"))
                    {
                        columnWidth = 100; // Largeur suffisante pour les codes postaux
                    }
                    else if (
                        column.FieldName.ToLower().Contains("ville")
                        || column.FieldName.ToLower().Contains("pays")
                        || column.FieldName.ToLower().Contains("poste")
                    )
                    {
                        columnWidth = 120; // Largeur suffisante pour les textes moyens
                    }
                    else if (
                        column.FieldName.ToLower().Contains("version")
                        || column.FieldName.ToLower().Contains("statut")
                        || column.FieldName.ToLower().Contains("actif")
                    )
                    {
                        columnWidth = 90; // Largeur suffisante pour les statuts/versions
                    }
                    else
                    {
                        columnWidth = 110; // Largeur par défaut pour les autres colonnes
                    }

                    // Appliquer la largeur minimale, puis utiliser BestFit si nécessaire
                    column.MinWidth = columnWidth;
                    column.Width = columnWidth;

                    // Permettre le redimensionnement des colonnes
                    column.OptionsColumn.FixedWidth = false;
                }

                // Utiliser BestFitColumns pour ajuster selon le contenu, tout en respectant les largeurs minimales
                gridView1.BestFitColumns();

                System.Diagnostics.Debug.WriteLine(
                    "✅ Largeur des colonnes ajustée avec scroll horizontal activé"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'ajustement des colonnes: {ex.Message}"
                );
            }
        }

        // Classe pour stocker les informations d'un attribut
        public class AttributeInfo
        {
            public string Name { get; set; }
            public string Type { get; set; }
            public string Nullable { get; set; }
            public int? MaxLength { get; set; }
            public string Description { get; set; }
            public List<string> Constraints { get; set; } = new List<string>();
        }

        // Méthode pour analyser le fichier XML et extraire les attributs et contraintes
        private List<AttributeInfo> AnalyzeXmlAttributes(string xmlContent)
        {
            var attributes = new List<AttributeInfo>();

            try
            {
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlContent);

                // Extraire la ligne de début
                int startLine = 2; // Valeur par défaut
                XmlNode lineNode = xmlDoc.SelectSingleNode("//line");
                if (lineNode != null)
                {
                    int.TryParse(lineNode.InnerText, out startLine);
                }

                // Extraire les colonnes/attributs
                XmlNodeList columnNodes = xmlDoc.SelectNodes("//colonne");
                foreach (XmlNode columnNode in columnNodes)
                {
                    var attribute = new AttributeInfo
                    {
                        Name = columnNode.Attributes["nom"]?.Value ?? "",
                        Type = columnNode.Attributes["type"]?.Value ?? "string",
                        Nullable = columnNode.Attributes["nullable"]?.Value ?? "null",
                    };

                    // Lire maxlength si présent
                    if (
                        columnNode.Attributes["maxlength"] != null
                        && int.TryParse(columnNode.Attributes["maxlength"].Value, out int maxLength)
                    )
                    {
                        attribute.MaxLength = maxLength;
                    }

                    // Générer une description basée sur le type et les contraintes
                    attribute.Description = GenerateAttributeDescription(attribute);

                    // Ajouter les contraintes spécifiques
                    attribute.Constraints = GenerateConstraints(attribute);

                    attributes.Add(attribute);
                }

                System.Diagnostics.Debug.WriteLine(
                    $"✅ {attributes.Count} attributs analysés depuis le fichier XML"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Erreur lors de l'analyse XML: {ex.Message}");
            }

            return attributes;
        }

        // Méthode pour générer une description d'attribut
        private string GenerateAttributeDescription(AttributeInfo attribute)
        {
            var description = $"Attribut '{attribute.Name}'";

            // Description du type
            switch (attribute.Type.ToLower())
            {
                case "string":
                    description += " - Texte libre";
                    break;
                case "number":
                case "int":
                    description += " - Nombre entier";
                    break;
                case "double":
                case "decimal":
                    description += " - Nombre décimal";
                    break;
                case "date":
                    description += " - Date";
                    break;
                case "bool":
                case "boolean":
                    description += " - Booléen (Vrai/Faux)";
                    break;
                case "email":
                    description += " - Adresse email";
                    break;
                default:
                    description += $" - Type: {attribute.Type}";
                    break;
            }

            // Description de la contrainte de nullité
            if (attribute.Nullable == "not null")
            {
                description += " (Obligatoire)";
            }
            else
            {
                description += " (Optionnel)";
            }

            return description;
        }

        // Méthode pour générer les contraintes d'un attribut
        private List<string> GenerateConstraints(AttributeInfo attribute)
        {
            var constraints = new List<string>();

            // Contrainte de nullité
            if (attribute.Nullable == "not null")
            {
                constraints.Add("• Valeur obligatoire (ne peut pas être vide)");
            }
            else
            {
                constraints.Add("• Valeur optionnelle (peut être vide)");
            }

            // Contraintes de type
            switch (attribute.Type.ToLower())
            {
                case "string":
                    constraints.Add("• Doit être du texte");
                    // Ajouter la contrainte maxlength si présente
                    if (attribute.MaxLength.HasValue)
                    {
                        constraints.Add(
                            $"• Longueur maximale: {attribute.MaxLength.Value} caractères"
                        );
                    }
                    break;
                case "number":
                case "int":
                    constraints.Add("• Doit être un nombre entier");
                    constraints.Add("• Exemples valides: 1, 25, -10, 0");
                    break;
                case "double":
                case "decimal":
                    constraints.Add("• Doit être un nombre décimal");
                    constraints.Add("• Exemples valides: 1.5, 25.99, -10.5, 0.0");
                    break;
                case "date":
                    constraints.Add("• Doit être une date valide");
                    constraints.Add("• Formats acceptés: JJ/MM/AAAA, AAAA-MM-JJ, ou format Excel");
                    break;
                case "bool":
                case "boolean":
                    constraints.Add("• Doit être Vrai ou Faux");
                    constraints.Add("• Exemples valides: true, false, 1, 0, oui, non");
                    break;
                case "email":
                    constraints.Add("• Doit être une adresse email valide");
                    constraints.Add("• Format: nom@domaine.com");
                    break;
            }

            // Contraintes spéciales basées sur le nom de l'attribut
            if (IsEmailColumn(attribute.Name))
            {
                constraints.Add("• Validation automatique du format email");
            }

            if (attribute.Name.ToLower().Contains("age"))
            {
                constraints.Add("• Recommandé: valeur entre 0 et 120");
            }

            if (
                attribute.Name.ToLower().Contains("salaire")
                || attribute.Name.ToLower().Contains("montant")
            )
            {
                constraints.Add("• Recommandé: valeur positive");
            }

            return constraints;
        }

        // Méthode pour afficher les informations des attributs dans l'interface
        private void DisplayAttributesInfo(List<AttributeInfo> attributes, string fileName)
        {
            try
            {
                // Demande utilisateur: ne plus afficher la section "INFORMATIONS DES ATTRIBUTS ET CONTRAINTES"
                // On masque le TextBox et on laisse la grille occuper tout l'espace.
                xmlContentTextBox.Visible = false;
                gridControl1.Dock = DockStyle.Fill;
                gridControl1.Refresh();
                gridView1.RefreshData();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Erreur lors de l'affichage des attributs: {ex.Message}",
                    "Erreur",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        // Méthode pour ajuster la taille du TextBox
        private void AdjustTextBoxSize()
        {
            try
            {
                // S'assurer que le TextBox est visible
                xmlContentTextBox.Visible = true;

                // Calculer la hauteur nécessaire basée sur le contenu
                int lineCount = xmlContentTextBox.Lines.Length;
                int lineHeight = 15; // Hauteur approximative d'une ligne
                int minHeight = 200;
                int maxHeight = 400;

                int calculatedHeight = Math.Max(
                    minHeight,
                    Math.Min(maxHeight, lineCount * lineHeight + 50)
                );

                // Ajuster la taille du TextBox
                xmlContentTextBox.Height = calculatedHeight;
                xmlContentTextBox.Width = this.ClientSize.Width - 20; // Utiliser la largeur de xmlContentTextBoxla fenêtre
                xmlContentTextBox.Location = new Point(0, 0);

                // S'assurer que le TextBox est au premier plan
                xmlContentTextBox.BringToFront();

                // Ajuster la position de la grille
                gridControl1.Location = new Point(0, calculatedHeight + 10);
                gridControl1.Height = this.ClientSize.Height - calculatedHeight - 150; // Réserver de l'espace pour les boutons
                gridControl1.Width = this.ClientSize.Width - 20;

                System.Diagnostics.Debug.WriteLine(
                    $"✅ TextBox ajusté - Hauteur: {calculatedHeight}px, Lignes: {lineCount}"
                );
                System.Diagnostics.Debug.WriteLine(
                    $"✅ TextBox Visible: {xmlContentTextBox.Visible}, Location: {xmlContentTextBox.Location}, Size: {xmlContentTextBox.Size}"
                );
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'ajustement du TextBox: {ex.Message}"
                );
            }
        }

        // Méthode pour ajuster la grille quand le TextBox est visible
        private void AdjustGridForTextBox()
        {
            try
            {
                if (xmlContentTextBox.Visible)
                {
                    // Ajuster la position et la taille de la grille
                    gridControl1.Location = new Point(0, xmlContentTextBox.Height + 10);
                    gridControl1.Height = this.ClientSize.Height - xmlContentTextBox.Height - 150;
                    gridControl1.Width = this.ClientSize.Width - 20;

                    // Forcer le redessinage
                    gridControl1.Refresh();
                    gridView1.RefreshData();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"Erreur lors de l'ajustement de la grille: {ex.Message}"
                );
            }
        }

        // Helpers pour écran d'attente (DevExpress SplashScreen) avec repli sur curseur
        private void ShowBusy(string caption, string description)
        {
            try
            {
                // Essayer d'utiliser le SplashScreenManager par défaut
                DevExpress.XtraSplashScreen.SplashScreenManager.ShowDefaultWaitForm();
                if (DevExpress.XtraSplashScreen.SplashScreenManager.Default != null)
                {
                    DevExpress.XtraSplashScreen.SplashScreenManager.Default.SetWaitFormCaption(
                        caption
                    );
                    DevExpress.XtraSplashScreen.SplashScreenManager.Default.SetWaitFormDescription(
                        description
                    );
                }
            }
            catch
            {
                // Repli sur le curseur d'attente
                this.Cursor = Cursors.WaitCursor;
            }
        }

        private void HideBusy()
        {
            try
            {
                if (DevExpress.XtraSplashScreen.SplashScreenManager.Default != null)
                {
                    DevExpress.XtraSplashScreen.SplashScreenManager.CloseDefaultWaitForm();
                }
            }
            catch
            {
                // Revenir au curseur normal si aucun SplashScreen
                this.Cursor = Cursors.Default;
            }
            finally
            {
                // Toujours s'assurer du curseur normal
                this.Cursor = Cursors.Default;
            }
        }
    }
}
