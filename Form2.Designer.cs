namespace import_excel
{
    partial class Form2
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form2));
            this.retourForm1Button = new DevExpress.XtraEditors.SimpleButton();
            this.uploadButton = new DevExpress.XtraEditors.SimpleButton();
            this.verifButton = new DevExpress.XtraEditors.SimpleButton();
            this.executerButton = new DevExpress.XtraEditors.SimpleButton();
            this.validerContraintesButton = new DevExpress.XtraEditors.SimpleButton();
            this.enregistrerButton = new DevExpress.XtraEditors.SimpleButton();
            this.gridControl1 = new DevExpress.XtraGrid.GridControl();
            this.gridView1 = new DevExpress.XtraGrid.Views.Grid.GridView();
            this.xmlContentTextBox = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2.Panel1)).BeginInit();
            this.splitContainerControl2.Panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2.Panel2)).BeginInit();
            this.splitContainerControl2.Panel2.SuspendLayout();
            this.splitContainerControl2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl.Panel1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl.Panel2)).BeginInit();
            this.splitContainerControl.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.gridControl1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.gridView1)).BeginInit();
            this.SuspendLayout();
            // 
            // Print_SimpleButton
            // 
            this.Print_SimpleButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("Print_SimpleButton.ImageOptions.Image")));
            this.Print_SimpleButton.ImageOptions.Location = DevExpress.XtraEditors.ImageLocation.MiddleLeft;
            this.Print_SimpleButton.Location = new System.Drawing.Point(309, 0);
            this.Print_SimpleButton.Visible = true;
            // 
            // splitContainerControl2
            // 
            // 
            // splitContainerControl2.Panel1
            // 
            this.splitContainerControl2.Panel1.Controls.Add(this.gridControl1);
            this.splitContainerControl2.Panel1.Controls.Add(this.xmlContentTextBox);
            // 
            // splitContainerControl2.Panel2
            // 
            this.splitContainerControl2.Panel2.Controls.Add(this.retourForm1Button);
            this.splitContainerControl2.Panel2.Controls.Add(this.uploadButton);
            this.splitContainerControl2.Panel2.Controls.Add(this.validerContraintesButton);
            this.splitContainerControl2.Panel2.Controls.Add(this.enregistrerButton);
            this.splitContainerControl2.Panel2.Controls.Add(this.verifButton);
            this.splitContainerControl2.Panel2.Controls.Add(this.executerButton);
            this.splitContainerControl2.Size = new System.Drawing.Size(1384, 610);
            // 
            // splitContainerControl
            // 
            this.splitContainerControl.Location = new System.Drawing.Point(8, 69);
            this.splitContainerControl.Size = new System.Drawing.Size(1384, 622);
            // 
            // retourForm1Button
            // 
            this.retourForm1Button.Dock = System.Windows.Forms.DockStyle.Right;
            this.retourForm1Button.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("retourForm1Button.ImageOptions.Image")));
            this.retourForm1Button.Location = new System.Drawing.Point(484, 0);
            this.retourForm1Button.Name = "retourForm1Button";
            this.retourForm1Button.Size = new System.Drawing.Size(150, 66);
            this.retourForm1Button.TabIndex = 3;
            this.retourForm1Button.Text = "Retour";
            this.retourForm1Button.Click += new System.EventHandler(this.retourForm1Button_Click);
            // 
            // uploadButton
            // 
            this.uploadButton.Dock = System.Windows.Forms.DockStyle.Right;
            this.uploadButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("uploadButton.ImageOptions.Image")));
            this.uploadButton.Location = new System.Drawing.Point(634, 0);
            this.uploadButton.Name = "uploadButton";
            this.uploadButton.Size = new System.Drawing.Size(150, 66);
            this.uploadButton.TabIndex = 0;
            this.uploadButton.Text = "Upload";
            this.uploadButton.Click += new System.EventHandler(this.uploadButton_Click);
            // 
            // verifButton
            // 
            this.verifButton.Dock = System.Windows.Forms.DockStyle.Right;
            this.verifButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("verifButton.ImageOptions.Image")));
            this.verifButton.Location = new System.Drawing.Point(1084, 0);
            this.verifButton.Name = "verifButton";
            this.verifButton.Size = new System.Drawing.Size(150, 66);
            this.verifButton.TabIndex = 1;
            this.verifButton.Text = "Vérification";
            this.verifButton.Click += new System.EventHandler(this.verifButton_Click);
            // 
            // executerButton
            // 
            this.executerButton.Dock = System.Windows.Forms.DockStyle.Right;
            this.executerButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("executerButton.ImageOptions.Image")));
            this.executerButton.Location = new System.Drawing.Point(1234, 0);
            this.executerButton.Name = "executerButton";
            this.executerButton.Size = new System.Drawing.Size(150, 66);
            this.executerButton.TabIndex = 2;
            this.executerButton.Text = "Exécuter";
            this.executerButton.Click += new System.EventHandler(this.executerButton_Click);
            // 
            // validerContraintesButton
            // 
            this.validerContraintesButton.Dock = System.Windows.Forms.DockStyle.Right;
            this.validerContraintesButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("validerContraintesButton.ImageOptions.Image")));
            this.validerContraintesButton.Location = new System.Drawing.Point(784, 0);
            this.validerContraintesButton.Name = "validerContraintesButton";
            this.validerContraintesButton.Size = new System.Drawing.Size(150, 66);
            this.validerContraintesButton.TabIndex = 5;
            this.validerContraintesButton.Text = "Valider contraintes";
            this.validerContraintesButton.Click += new System.EventHandler(this.validerContraintesButton_Click);
            // 
            // enregistrerButton
            // 
            this.enregistrerButton.Dock = System.Windows.Forms.DockStyle.Right;
            this.enregistrerButton.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("enregistrerButton.ImageOptions.Image")));
            this.enregistrerButton.Location = new System.Drawing.Point(934, 0);
            this.enregistrerButton.Name = "enregistrerButton";
            this.enregistrerButton.Size = new System.Drawing.Size(150, 66);
            this.enregistrerButton.TabIndex = 6;
            this.enregistrerButton.Text = "Enregistrer";
            this.enregistrerButton.Click += new System.EventHandler(this.enregistrerButton_Click);
            // 
            // gridControl1
            // 
            this.gridControl1.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.gridControl1.Location = new System.Drawing.Point(0, 0);
            this.gridControl1.MainView = this.gridView1;
            this.gridControl1.Name = "gridControl1";
            this.gridControl1.Size = new System.Drawing.Size(6328, 920);
            this.gridControl1.TabIndex = 0;
            this.gridControl1.ViewCollection.AddRange(new DevExpress.XtraGrid.Views.Base.BaseView[] {
            this.gridView1});
            // 
            // gridView1
            // 
            this.gridView1.GridControl = this.gridControl1;
            this.gridView1.HorzScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            this.gridView1.Name = "gridView1";
            this.gridView1.OptionsView.ColumnAutoWidth = false;
            // 
            // xmlContentTextBox
            // 
            this.xmlContentTextBox.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.xmlContentTextBox.BackColor = System.Drawing.Color.LightYellow;
            this.xmlContentTextBox.Font = new System.Drawing.Font("Consolas", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.xmlContentTextBox.Location = new System.Drawing.Point(0, 0);
            this.xmlContentTextBox.Multiline = true;
            this.xmlContentTextBox.Name = "xmlContentTextBox";
            this.xmlContentTextBox.ReadOnly = true;
            this.xmlContentTextBox.ScrollBars = System.Windows.Forms.ScrollBars.Both;
            this.xmlContentTextBox.Size = new System.Drawing.Size(6946, 150);
            this.xmlContentTextBox.TabIndex = 1;
            this.xmlContentTextBox.Text = "Zone d\'affichage du contenu XML - Visible uniquement lors du traitement";
            // 
            // Form2
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1400, 700);
            this.Margin = new System.Windows.Forms.Padding(3, 6, 3, 6);
            this.Name = "Form2";
            this.Padding = new System.Windows.Forms.Padding(8, 9, 8, 9);
            this.Text = "Formulaire 2";
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2.Panel1)).EndInit();
            this.splitContainerControl2.Panel1.ResumeLayout(false);
            this.splitContainerControl2.Panel1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2.Panel2)).EndInit();
            this.splitContainerControl2.Panel2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl2)).EndInit();
            this.splitContainerControl2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl.Panel1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl.Panel2)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainerControl)).EndInit();
            this.splitContainerControl.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.gridControl1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.gridView1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.SimpleButton uploadButton;
        private DevExpress.XtraEditors.SimpleButton verifButton;
        private DevExpress.XtraEditors.SimpleButton executerButton;
        private DevExpress.XtraEditors.SimpleButton retourForm1Button;
        private DevExpress.XtraGrid.GridControl gridControl1;
        private DevExpress.XtraGrid.Views.Grid.GridView gridView1;
        private System.Windows.Forms.TextBox xmlContentTextBox;
        private DevExpress.XtraEditors.SimpleButton validerContraintesButton;
        private DevExpress.XtraEditors.SimpleButton enregistrerButton;
    }
}