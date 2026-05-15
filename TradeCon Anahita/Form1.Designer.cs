namespace TCProgram
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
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
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            DataGridViewCellStyle dataGridViewCellStyle1 = new DataGridViewCellStyle();
            DataGridViewCellStyle dataGridViewCellStyle2 = new DataGridViewCellStyle();
            DataGridViewCellStyle dataGridViewCellStyle3 = new DataGridViewCellStyle();
            DataGridViewCellStyle dataGridViewCellStyle4 = new DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            button1 = new Button();
            button2 = new Button();
            button3 = new Button();
            dataGridView1 = new DataGridView();
            no = new DataGridViewTextBoxColumn();
            CustomerCode = new DataGridViewTextBoxColumn();
            Brokerage = new DataGridViewTextBoxColumn();
            Market = new DataGridViewTextBoxColumn();
            BS = new DataGridViewTextBoxColumn();
            ShareName = new DataGridViewTextBoxColumn();
            Price = new DataGridViewTextBoxColumn();
            Qty = new DataGridViewTextBoxColumn();
            Value = new DataGridViewTextBoxColumn();
            Fee = new DataGridViewTextBoxColumn();
            tableLayoutPanel1 = new TableLayoutPanel();
            CompileButton = new Button();
            DataButton = new Button();
            ClearAllButton = new Button();
            Archive = new Button();
            Settings = new Button();
            ReadExcel = new Button();
            SaveButton = new Button();
            tableLayoutPanel2 = new TableLayoutPanel();
            comboBox3 = new ComboBox();
            comboBox2 = new ComboBox();
            comboBox1 = new ComboBox();
            ((System.ComponentModel.ISupportInitialize)dataGridView1).BeginInit();
            tableLayoutPanel1.SuspendLayout();
            tableLayoutPanel2.SuspendLayout();
            SuspendLayout();
            // 
            // button1
            // 
            button1.BackColor = SystemColors.Desktop;
            button1.Cursor = Cursors.Hand;
            button1.Dock = DockStyle.Fill;
            button1.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            button1.ForeColor = SystemColors.ButtonFace;
            button1.Location = new Point(0, 0);
            button1.Margin = new Padding(0);
            button1.Name = "button1";
            button1.Size = new Size(327, 64);
            button1.TabIndex = 0;
            button1.Text = "Database";
            button1.UseVisualStyleBackColor = false;
            button1.Click += OpenDatabase;
            // 
            // button2
            // 
            button2.BackColor = Color.DarkRed;
            button2.Cursor = Cursors.Hand;
            button2.Dock = DockStyle.Fill;
            button2.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            button2.ForeColor = Color.White;
            button2.Location = new Point(0, 64);
            button2.Margin = new Padding(0);
            button2.Name = "button2";
            button2.Size = new Size(327, 64);
            button2.TabIndex = 1;
            button2.Text = "Buy";
            button2.UseVisualStyleBackColor = false;
            button2.Click += BuyButton_Click;
            // 
            // button3
            // 
            button3.BackColor = Color.ForestGreen;
            button3.Cursor = Cursors.Hand;
            button3.Dock = DockStyle.Fill;
            button3.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            button3.ForeColor = Color.White;
            button3.Location = new Point(327, 64);
            button3.Margin = new Padding(0);
            button3.Name = "button3";
            button3.Size = new Size(327, 64);
            button3.TabIndex = 2;
            button3.Text = "Sell";
            button3.UseVisualStyleBackColor = false;
            button3.Click += SellButton_Click;
            // 
            // dataGridView1
            // 
            dataGridView1.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridView1.Columns.AddRange(new DataGridViewColumn[] { no, CustomerCode, Brokerage, Market, BS, ShareName, Price, Qty, Value, Fee });
            tableLayoutPanel1.SetColumnSpan(dataGridView1, 6);
            dataGridView1.Dock = DockStyle.Fill;
            dataGridView1.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView1.Location = new Point(3, 174);
            dataGridView1.Name = "dataGridView1";
            dataGridView1.RowHeadersVisible = false;
            dataGridView1.RowHeadersWidth = 51;
            dataGridView1.RowTemplate.Height = 29;
            dataGridView1.Size = new Size(1303, 684);
            dataGridView1.TabIndex = 3;
            dataGridView1.CellDoubleClick += DataGridView1_CellDoubleClick;
            // 
            // no
            // 
            no.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            no.DataPropertyName = "no";
            no.FillWeight = 53.4759445F;
            no.HeaderText = "No.";
            no.MinimumWidth = 6;
            no.Name = "no";
            no.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // CustomerCode
            // 
            CustomerCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            CustomerCode.DataPropertyName = "CustomerCode";
            CustomerCode.FillWeight = 105.16935F;
            CustomerCode.HeaderText = "Customer Code";
            CustomerCode.MinimumWidth = 6;
            CustomerCode.Name = "CustomerCode";
            CustomerCode.Resizable = DataGridViewTriState.True;
            CustomerCode.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Brokerage
            // 
            Brokerage.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Brokerage.DataPropertyName = "Brokerage";
            Brokerage.FillWeight = 105.16935F;
            Brokerage.HeaderText = "Brokerage";
            Brokerage.MinimumWidth = 6;
            Brokerage.Name = "Brokerage";
            Brokerage.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Market
            // 
            Market.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Market.DataPropertyName = "Market";
            Market.FillWeight = 105.16935F;
            Market.HeaderText = "Market";
            Market.MinimumWidth = 6;
            Market.Name = "Market";
            Market.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // BS
            // 
            BS.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            BS.DataPropertyName = "BSString";
            BS.FillWeight = 105.16935F;
            BS.HeaderText = "B/S";
            BS.MinimumWidth = 6;
            BS.Name = "BS";
            BS.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // ShareName
            // 
            ShareName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            ShareName.DataPropertyName = "ShareName";
            ShareName.FillWeight = 105.16935F;
            ShareName.HeaderText = "Share";
            ShareName.MinimumWidth = 6;
            ShareName.Name = "ShareName";
            ShareName.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Price
            // 
            Price.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Price.DataPropertyName = "PriceAsString";
            dataGridViewCellStyle1.Alignment = DataGridViewContentAlignment.MiddleRight;
            Price.DefaultCellStyle = dataGridViewCellStyle1;
            Price.FillWeight = 105.16935F;
            Price.HeaderText = "Price";
            Price.MinimumWidth = 6;
            Price.Name = "Price";
            Price.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Qty
            // 
            Qty.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Qty.DataPropertyName = "QtyAsString";
            dataGridViewCellStyle2.Alignment = DataGridViewContentAlignment.MiddleRight;
            Qty.DefaultCellStyle = dataGridViewCellStyle2;
            Qty.FillWeight = 105.16935F;
            Qty.HeaderText = "Qty";
            Qty.MinimumWidth = 6;
            Qty.Name = "Qty";
            Qty.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Value
            // 
            Value.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Value.DataPropertyName = "ValueAsString";
            dataGridViewCellStyle3.Alignment = DataGridViewContentAlignment.MiddleRight;
            Value.DefaultCellStyle = dataGridViewCellStyle3;
            Value.FillWeight = 105.16935F;
            Value.HeaderText = "Value";
            Value.MinimumWidth = 6;
            Value.Name = "Value";
            Value.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // Fee
            // 
            Fee.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            Fee.DataPropertyName = "FeeAsString";
            dataGridViewCellStyle4.Alignment = DataGridViewContentAlignment.MiddleRight;
            Fee.DefaultCellStyle = dataGridViewCellStyle4;
            Fee.FillWeight = 105.16935F;
            Fee.HeaderText = "Fee";
            Fee.MinimumWidth = 6;
            Fee.Name = "Fee";
            Fee.SortMode = DataGridViewColumnSortMode.NotSortable;
            // 
            // tableLayoutPanel1
            // 
            tableLayoutPanel1.ColumnCount = 6;
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel1.Controls.Add(button1, 0, 0);
            tableLayoutPanel1.Controls.Add(button3, 1, 1);
            tableLayoutPanel1.Controls.Add(button2, 0, 1);
            tableLayoutPanel1.Controls.Add(CompileButton, 4, 1);
            tableLayoutPanel1.Controls.Add(DataButton, 1, 0);
            tableLayoutPanel1.Controls.Add(ClearAllButton, 2, 1);
            tableLayoutPanel1.Controls.Add(Archive, 2, 0);
            tableLayoutPanel1.Controls.Add(Settings, 5, 0);
            tableLayoutPanel1.Controls.Add(ReadExcel, 4, 0);
            tableLayoutPanel1.Controls.Add(SaveButton, 3, 0);
            tableLayoutPanel1.Controls.Add(dataGridView1, 0, 3);
            tableLayoutPanel1.Controls.Add(tableLayoutPanel2, 0, 2);
            tableLayoutPanel1.Dock = DockStyle.Fill;
            tableLayoutPanel1.Location = new Point(0, 0);
            tableLayoutPanel1.Margin = new Padding(0);
            tableLayoutPanel1.Name = "tableLayoutPanel1";
            tableLayoutPanel1.RowCount = 4;
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 7.5F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 7.5F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 5F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 80F));
            tableLayoutPanel1.Size = new Size(1309, 861);
            tableLayoutPanel1.TabIndex = 4;
            // 
            // CompileButton
            // 
            CompileButton.AutoSize = true;
            CompileButton.BackColor = Color.Firebrick;
            tableLayoutPanel1.SetColumnSpan(CompileButton, 2);
            CompileButton.Cursor = Cursors.Hand;
            CompileButton.Dock = DockStyle.Fill;
            CompileButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            CompileButton.ForeColor = Color.White;
            CompileButton.Location = new Point(983, 67);
            CompileButton.Name = "CompileButton";
            CompileButton.Size = new Size(323, 58);
            CompileButton.TabIndex = 4;
            CompileButton.Text = "Compile";
            CompileButton.UseVisualStyleBackColor = false;
            CompileButton.Click += CompileButton_Click;
            // 
            // DataButton
            // 
            DataButton.BackColor = Color.FromArgb(64, 64, 64);
            DataButton.Cursor = Cursors.Hand;
            DataButton.Dock = DockStyle.Fill;
            DataButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            DataButton.ForeColor = Color.White;
            DataButton.Location = new Point(330, 3);
            DataButton.Name = "DataButton";
            DataButton.Size = new Size(321, 58);
            DataButton.TabIndex = 5;
            DataButton.Text = "Data User";
            DataButton.UseVisualStyleBackColor = false;
            DataButton.Click += DataButton_Click;
            // 
            // ClearAllButton
            // 
            ClearAllButton.BackColor = Color.DarkCyan;
            tableLayoutPanel1.SetColumnSpan(ClearAllButton, 2);
            ClearAllButton.Cursor = Cursors.Hand;
            ClearAllButton.Dock = DockStyle.Fill;
            ClearAllButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            ClearAllButton.ForeColor = Color.White;
            ClearAllButton.Location = new Point(657, 67);
            ClearAllButton.Name = "ClearAllButton";
            ClearAllButton.Size = new Size(320, 58);
            ClearAllButton.TabIndex = 7;
            ClearAllButton.Text = "Clear All";
            ClearAllButton.UseVisualStyleBackColor = false;
            ClearAllButton.Click += ClearAllButton_Click;
            // 
            // Archive
            // 
            Archive.BackColor = Color.FromArgb(210, 80, 0);
            Archive.Cursor = Cursors.Hand;
            Archive.Dock = DockStyle.Fill;
            Archive.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            Archive.ForeColor = Color.White;
            Archive.Location = new Point(657, 3);
            Archive.Name = "Archive";
            Archive.Size = new Size(157, 58);
            Archive.TabIndex = 8;
            Archive.Text = "History";
            Archive.UseVisualStyleBackColor = false;
            Archive.Click += Archive_Click;
            // 
            // Settings
            // 
            Settings.BackColor = Color.MidnightBlue;
            Settings.Cursor = Cursors.Hand;
            Settings.Dock = DockStyle.Fill;
            Settings.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            Settings.ForeColor = Color.White;
            Settings.Location = new Point(1146, 3);
            Settings.Name = "Settings";
            Settings.Size = new Size(160, 58);
            Settings.TabIndex = 6;
            Settings.Text = "Settings";
            Settings.UseVisualStyleBackColor = false;
            Settings.Click += Settings_Click;
            // 
            // ReadExcel
            // 
            ReadExcel.BackColor = Color.DarkOliveGreen;
            ReadExcel.Cursor = Cursors.Hand;
            ReadExcel.Dock = DockStyle.Fill;
            ReadExcel.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            ReadExcel.ForeColor = Color.White;
            ReadExcel.Location = new Point(983, 3);
            ReadExcel.Name = "ReadExcel";
            ReadExcel.Size = new Size(157, 58);
            ReadExcel.TabIndex = 9;
            ReadExcel.Text = "Read Excel";
            ReadExcel.UseVisualStyleBackColor = false;
            ReadExcel.Click += ReadExcel_Click;
            // 
            // SaveButton
            // 
            SaveButton.BackColor = Color.Maroon;
            SaveButton.Dock = DockStyle.Fill;
            SaveButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            SaveButton.ForeColor = Color.White;
            SaveButton.Location = new Point(820, 3);
            SaveButton.Name = "SaveButton";
            SaveButton.Size = new Size(157, 58);
            SaveButton.TabIndex = 10;
            SaveButton.Text = "Save As";
            SaveButton.UseVisualStyleBackColor = false;
            SaveButton.Click += SaveButton_Click;
            // 
            // tableLayoutPanel2
            // 
            tableLayoutPanel2.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            tableLayoutPanel2.ColumnCount = 8;
            tableLayoutPanel1.SetColumnSpan(tableLayoutPanel2, 6);
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 12.5F));
            tableLayoutPanel2.Controls.Add(comboBox3, 0, 0);
            tableLayoutPanel2.Controls.Add(comboBox2, 0, 0);
            tableLayoutPanel2.Controls.Add(comboBox1, 0, 0);
            tableLayoutPanel2.Location = new Point(0, 128);
            tableLayoutPanel2.Margin = new Padding(0);
            tableLayoutPanel2.Name = "tableLayoutPanel2";
            tableLayoutPanel2.RowCount = 1;
            tableLayoutPanel2.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            tableLayoutPanel2.Size = new Size(1309, 43);
            tableLayoutPanel2.TabIndex = 11;
            // 
            // comboBox3
            // 
            comboBox3.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            comboBox3.BackColor = SystemColors.Menu;
            comboBox3.Cursor = Cursors.Hand;
            comboBox3.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox3.FormattingEnabled = true;
            comboBox3.Items.AddRange(new object[] { "Front End", "Input Data", "Daily Report (Cashflow)" });
            comboBox3.Location = new Point(329, 7);
            comboBox3.Name = "comboBox3";
            comboBox3.Size = new Size(157, 28);
            comboBox3.TabIndex = 2;
            comboBox3.DropDown += MainFormComboBox_Dropdown;
            comboBox3.SelectionChangeCommitted += FrontEndDropdown_Committed;
            comboBox3.DropDownClosed += MainFormComboBox_DropdownClosed;
            // 
            // comboBox2
            // 
            comboBox2.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            comboBox2.BackColor = SystemColors.Menu;
            comboBox2.Cursor = Cursors.Hand;
            comboBox2.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox2.FormattingEnabled = true;
            comboBox2.Items.AddRange(new object[] { "Monthly Reports", "Create Monthly Report", "Create Trade Summary", "Show Daily Report Data" });
            comboBox2.Location = new Point(166, 7);
            comboBox2.Name = "comboBox2";
            comboBox2.Size = new Size(157, 28);
            comboBox2.TabIndex = 1;
            comboBox2.DropDown += MainFormComboBox_Dropdown;
            comboBox2.SelectionChangeCommitted += MonthlyReportDropdown_Committed;
            comboBox2.DropDownClosed += MainFormComboBox_DropdownClosed;
            // 
            // comboBox1
            // 
            comboBox1.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            comboBox1.BackColor = SystemColors.Menu;
            comboBox1.Cursor = Cursors.Hand;
            comboBox1.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox1.FormattingEnabled = true;
            comboBox1.Items.AddRange(new object[] { "Daily Reports", "Balance (Broker)", "Balance (Client)", "Cashflow", "Stock", "Cashflow - Archive", "Stock - Archive", "Edit Balance (Broker)", "Edit Balance (Client)", "Edit Stock", "Undo Balance (Broker)", "Undo Balance (Client)", "Undo Stock", "Deposit Customer", "Withdraw Customer", "Deposit Brokerage", "Withdraw Brokerage", "Create Position Report", "Edit Position Report" });
            comboBox1.Location = new Point(3, 7);
            comboBox1.Name = "comboBox1";
            comboBox1.Size = new Size(157, 28);
            comboBox1.TabIndex = 0;
            comboBox1.DropDown += MainFormComboBox_Dropdown;
            comboBox1.SelectionChangeCommitted += DailyReportDropdown_Committed;
            comboBox1.DropDownClosed += MainFormComboBox_DropdownClosed;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(1309, 861);
            Controls.Add(tableLayoutPanel1);
            Icon = (Icon)resources.GetObject("$this.Icon");
            KeyPreview = true;
            Name = "Form1";
            Text = "Main Form";
            WindowState = FormWindowState.Maximized;
            KeyDown += Form1_KeyDown;
            ((System.ComponentModel.ISupportInitialize)dataGridView1).EndInit();
            tableLayoutPanel1.ResumeLayout(false);
            tableLayoutPanel1.PerformLayout();
            tableLayoutPanel2.ResumeLayout(false);
            ResumeLayout(false);
        }

        #endregion

        private Button button1;
        private Button button2;
        private Button button3;
        private DataGridView dataGridView1;
        private TableLayoutPanel tableLayoutPanel1;
        private Button CompileButton;
        private Button DataButton;
        private Button Settings;
        private Button ClearAllButton;
        private Button Archive;
        private Button ReadExcel;
        private DataGridViewTextBoxColumn no;
        private DataGridViewTextBoxColumn CustomerCode;
        private DataGridViewTextBoxColumn Brokerage;
        private DataGridViewTextBoxColumn Market;
        private DataGridViewTextBoxColumn BS;
        private DataGridViewTextBoxColumn ShareName;
        private DataGridViewTextBoxColumn Price;
        private DataGridViewTextBoxColumn Qty;
        private DataGridViewTextBoxColumn Value;
        private DataGridViewTextBoxColumn Fee;
        private Button SaveButton;
        private TableLayoutPanel tableLayoutPanel2;
        private ComboBox comboBox1;
        private ComboBox comboBox2;
        private ComboBox comboBox3;
    }
}