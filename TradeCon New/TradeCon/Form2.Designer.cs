namespace TCProgram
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
            tableLayoutPanel1 = new TableLayoutPanel();
            CustomerButton = new Button();
            BrokerageButton = new Button();
            panel1 = new Panel();
            tableLayoutPanel1.SuspendLayout();
            panel1.SuspendLayout();
            SuspendLayout();
            // 
            // tableLayoutPanel1
            // 
            tableLayoutPanel1.BackColor = Color.Transparent;
            tableLayoutPanel1.ColumnCount = 6;
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.666666F));
            tableLayoutPanel1.Controls.Add(CustomerButton, 0, 0);
            tableLayoutPanel1.Controls.Add(BrokerageButton, 3, 0);
            tableLayoutPanel1.Location = new Point(0, 0);
            tableLayoutPanel1.Name = "tableLayoutPanel1";
            tableLayoutPanel1.RowCount = 10;
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
            tableLayoutPanel1.Size = new Size(771, 450);
            tableLayoutPanel1.TabIndex = 0;
            // 
            // CustomerButton
            // 
            CustomerButton.BackColor = Color.DarkRed;
            tableLayoutPanel1.SetColumnSpan(CustomerButton, 3);
            CustomerButton.Cursor = Cursors.Hand;
            CustomerButton.Dock = DockStyle.Fill;
            CustomerButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            CustomerButton.ForeColor = Color.White;
            CustomerButton.Location = new Point(3, 3);
            CustomerButton.Name = "CustomerButton";
            CustomerButton.Size = new Size(378, 39);
            CustomerButton.TabIndex = 0;
            CustomerButton.Text = "Customer";
            CustomerButton.UseVisualStyleBackColor = false;
            CustomerButton.Click += CustomerButtonRedirect;
            // 
            // BrokerageButton
            // 
            BrokerageButton.BackColor = Color.ForestGreen;
            tableLayoutPanel1.SetColumnSpan(BrokerageButton, 3);
            BrokerageButton.Cursor = Cursors.Hand;
            BrokerageButton.Dock = DockStyle.Fill;
            BrokerageButton.Font = new Font("Segoe UI", 19.8000011F, FontStyle.Bold, GraphicsUnit.Point);
            BrokerageButton.ForeColor = Color.White;
            BrokerageButton.Location = new Point(387, 3);
            BrokerageButton.Name = "BrokerageButton";
            BrokerageButton.Size = new Size(381, 39);
            BrokerageButton.TabIndex = 1;
            BrokerageButton.Text = "Brokerage";
            BrokerageButton.UseVisualStyleBackColor = false;
            BrokerageButton.Click += BrokerageButtonRedirect;
            // 
            // panel1
            // 
            panel1.AutoScroll = true;
            panel1.Controls.Add(tableLayoutPanel1);
            panel1.Dock = DockStyle.Fill;
            panel1.Location = new Point(0, 0);
            panel1.Name = "panel1";
            panel1.Size = new Size(771, 450);
            panel1.TabIndex = 1;
            panel1.SizeChanged += ResizeTableLayoutPanel;
            // 
            // Form2
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            BackColor = Color.White;
            ClientSize = new Size(771, 450);
            Controls.Add(panel1);
            Icon = (Icon)resources.GetObject("$this.Icon");
            KeyPreview = true;
            Name = "Form2";
            Text = "Database";
            WindowState = FormWindowState.Maximized;
            KeyDown += Form2_KeyDown;
            tableLayoutPanel1.ResumeLayout(false);
            panel1.ResumeLayout(false);
            ResumeLayout(false);
        }

        #endregion

        private TableLayoutPanel tableLayoutPanel1;
        private Button CustomerButton;
        private Button BrokerageButton;
        private Panel panel1;
    }
}