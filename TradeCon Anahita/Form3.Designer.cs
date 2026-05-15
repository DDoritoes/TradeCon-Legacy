namespace TCProgram
{
    partial class Form3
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form3));
            tableLayoutPanel1 = new TableLayoutPanel();
            label1 = new Label();
            SettingsCheckList = new CheckedListBox();
            PDFFolderButton = new Button();
            label2 = new Label();
            ExcelFolderButton = new Button();
            tableLayoutPanel1.SuspendLayout();
            SuspendLayout();
            // 
            // tableLayoutPanel1
            // 
            tableLayoutPanel1.ColumnCount = 4;
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 300F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 300F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tableLayoutPanel1.Controls.Add(label1, 1, 0);
            tableLayoutPanel1.Controls.Add(SettingsCheckList, 0, 0);
            tableLayoutPanel1.Controls.Add(PDFFolderButton, 2, 0);
            tableLayoutPanel1.Controls.Add(label2, 1, 1);
            tableLayoutPanel1.Controls.Add(ExcelFolderButton, 2, 1);
            tableLayoutPanel1.Dock = DockStyle.Fill;
            tableLayoutPanel1.Location = new Point(0, 0);
            tableLayoutPanel1.Name = "tableLayoutPanel1";
            tableLayoutPanel1.RowCount = 4;
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Absolute, 35F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Absolute, 35F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Absolute, 35F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Absolute, 20F));
            tableLayoutPanel1.Size = new Size(800, 450);
            tableLayoutPanel1.TabIndex = 0;
            // 
            // label1
            // 
            label1.AutoSize = true;
            label1.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point);
            label1.Location = new Point(303, 0);
            label1.Name = "label1";
            label1.Size = new Size(114, 28);
            label1.TabIndex = 1;
            label1.Text = "PDF Folder";
            // 
            // SettingsCheckList
            // 
            SettingsCheckList.BackColor = SystemColors.Control;
            SettingsCheckList.BorderStyle = BorderStyle.None;
            SettingsCheckList.CheckOnClick = true;
            SettingsCheckList.Dock = DockStyle.Fill;
            SettingsCheckList.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point);
            SettingsCheckList.FormattingEnabled = true;
            SettingsCheckList.Items.AddRange(new object[] { "Auto Archive", "Auto Reopen Forms", "Auto Save PDF", "Auto Update Stock", "Auto Update Balance", "Always Apply Materai", "Include Materai in Cashflow Calculations" });
            SettingsCheckList.Location = new Point(3, 3);
            SettingsCheckList.Name = "SettingsCheckList";
            tableLayoutPanel1.SetRowSpan(SettingsCheckList, 4);
            SettingsCheckList.Size = new Size(294, 444);
            SettingsCheckList.TabIndex = 0;
            SettingsCheckList.ItemCheck += SettingsCheckList_ItemCheck;
            // 
            // PDFFolderButton
            // 
            PDFFolderButton.Dock = DockStyle.Fill;
            PDFFolderButton.Font = new Font("Segoe UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
            PDFFolderButton.Location = new Point(453, 3);
            PDFFolderButton.Name = "PDFFolderButton";
            PDFFolderButton.Size = new Size(294, 29);
            PDFFolderButton.TabIndex = 3;
            PDFFolderButton.Text = "Set Folder";
            PDFFolderButton.UseVisualStyleBackColor = true;
            PDFFolderButton.Click += PDFFolderButton_Click;
            // 
            // label2
            // 
            label2.AutoSize = true;
            label2.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point);
            label2.Location = new Point(303, 35);
            label2.Name = "label2";
            label2.Size = new Size(126, 28);
            label2.TabIndex = 2;
            label2.Text = "Excel Folder";
            // 
            // ExcelFolderButton
            // 
            ExcelFolderButton.Dock = DockStyle.Fill;
            ExcelFolderButton.Font = new Font("Segoe UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
            ExcelFolderButton.Location = new Point(453, 38);
            ExcelFolderButton.Name = "ExcelFolderButton";
            ExcelFolderButton.Size = new Size(294, 29);
            ExcelFolderButton.TabIndex = 4;
            ExcelFolderButton.Text = "Set Folder";
            ExcelFolderButton.UseVisualStyleBackColor = true;
            ExcelFolderButton.Click += ExcelFolderButton_Click;
            // 
            // Form3
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(800, 450);
            Controls.Add(tableLayoutPanel1);
            Icon = (Icon)resources.GetObject("$this.Icon");
            KeyPreview = true;
            Name = "Form3";
            Text = "Settings";
            WindowState = FormWindowState.Maximized;
            tableLayoutPanel1.ResumeLayout(false);
            tableLayoutPanel1.PerformLayout();
            ResumeLayout(false);
        }

        #endregion

        private TableLayoutPanel tableLayoutPanel1;
        private CheckedListBox SettingsCheckList;
        private Label label1;
        private Label label2;
        private Button ExcelFolderButton;
        private Button PDFFolderButton;
    }
}