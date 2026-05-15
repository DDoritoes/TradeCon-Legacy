using System.Globalization;
using System.Management;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using System.Diagnostics;
using Newtonsoft.Json;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Reflection;
using OfficeOpenXml;
using System.Text.RegularExpressions;
using System.Text;
using System.Security.Cryptography;
using Microsoft.VisualBasic;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using System.IO;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateTime;
using static System.Net.Mime.MediaTypeNames;
using System.Collections;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using System.ComponentModel.Design;
using System;
using OfficeOpenXml.Drawing.Chart;
using System.Xml; 

namespace TCProgram
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();

            //Copy Protection
            PerformAuthCheck();

            dataGridView1.AutoGenerateColumns = false;
            RefreshDataGridView();

            //Speeds up datagridview rendering
            SetDoubleBuffer(dataGridView1, true);

            //Sets Combobox
            ComboBox[] cb = { comboBox1, comboBox2, comboBox3 };
            SetCombobox(cb);
        }

        //Detects key down events

        private void Form1_KeyDown(object sender, KeyEventArgs e)
        {
            HashSet<Keys> ValidKeys = new() { Keys.F2, Keys.F4, Keys.F5, Keys.F6, Keys.F7, Keys.F8, Keys.F9, Keys.F10, Keys.F11 };
            if (!ValidKeys.Contains(e.KeyCode)) { return; }
            if (e.KeyCode == Keys.F2)
            {
                InputBox("Enter information", "Buy Form", false); return;
            }
            if (e.KeyCode == Keys.F4)
            {
                InputBox("Enter information", "Sell Form", true); return;
            }
            if (e.KeyCode == Keys.F5)
            {
                if (Control.ModifierKeys == (Keys.Shift | Keys.Control)) { UndoCustomerTracker(); return; }
                if (Control.ModifierKeys == Keys.Shift) { ShowCustomerTracker(); return; }
                if (Control.ModifierKeys == Keys.Control) { DailyReportBalance(true); return; }
            }
            if (e.KeyCode == Keys.F6)
            {
                if (Control.ModifierKeys == (Keys.Shift | Keys.Control)) { UndoPersonelTracker(); return; }
                if (Control.ModifierKeys == Keys.Shift) { ShowPersonelTracker(); return; }
                if (Control.ModifierKeys == Keys.Control) { DailyReportStockCompile(true); return; }
                DailyReportStockCompile(); return;
            }
            if (e.KeyCode == Keys.F7)
            {
                if (Control.ModifierKeys == (Keys.Shift | Keys.Control)) { UndoBrokerageTracker(); return; }
                if (Control.ModifierKeys == Keys.Shift) { ShowBrokerageTracker(); return; }
                if (Control.ModifierKeys == Keys.Control) { DailyReportCashflowCompile(true); return; }
                if (Control.ModifierKeys == Keys.Alt) { DailyReportBalance(); return; }
                DailyReportCashflowCompile(); return;
            }
            if (e.KeyCode == Keys.F8)
            {
                if (Control.ModifierKeys == Keys.Alt) { DailyReportFrontCashflow(); return; }
                ShowDailyReportForm(); return;
            }
            if (e.KeyCode == Keys.F9)
            {
                if (Control.ModifierKeys == Keys.Shift) { ShowDailyReportData(); return; }
                ShowMonthlyCompileForm(); return;
            }
            if (e.KeyCode == Keys.F10)
            {
                TradingSummary(); return;
            }
            if (e.KeyCode == Keys.F11) 
            {
                if(Control.ModifierKeys == Keys.Shift) { ShowCurrentAccountForm(); return; }
                CustomReport(DailyReportStockCompileNew(), DailyReportCashflowCompileNew());
            }
        }

        //Methods for button clicks

        private void OpenDatabase(object sender, EventArgs e)
        {
            Form2 database = new();
            database.Show();
        }

        private void BuyButton_Click(object sender, EventArgs e)
        {
            InputBox("Enter information", "Buy Form", false);
        }

        private void SellButton_Click(object sender, EventArgs e)
        {
            InputBox("Enter information", "Sell Form", true);
        }

        private void DataButton_Click(object sender, EventArgs e)
        {
            if (!AuthCheckData()) { return; }
            DataGridViewTextBoxColumn BankAccount = new();
            BankAccount.Name = "BankAccount";
            BankAccount.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            BankAccount.DataPropertyName = "BankAccount";
            BankAccount.FillWeight = 2F;
            BankAccount.HeaderText = "Bank Acc.";
            BankAccount.MinimumWidth = 6;
            DataGridViewTextBoxColumn BankNumber = new();
            BankNumber.Name = "BankNumber";
            BankNumber.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            BankNumber.DataPropertyName = "BankNumber";
            BankNumber.FillWeight = 2F;
            BankNumber.HeaderText = "Rek No.";
            BankNumber.MinimumWidth = 6;
            DataGridViewTextBoxColumn BankName = new();
            BankName.Name = "BankName";
            BankName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            BankName.DataPropertyName = "BankName";
            BankName.FillWeight = 2F;
            BankName.HeaderText = "A/N.";
            BankName.MinimumWidth = 6;

            CompanyData CompanyData = parseCompanyData();

            Form inputBox = new()
            {
                Text = "Company Data",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 265,
                MaximizeBox = false
            };

            Label CompanyNameLabel = new();
            CompanyNameLabel.Text = "Company Name:";
            CompanyNameLabel.SetBounds(10, 10, 230, 20);

            Label CompanyName = new();
            CompanyName.Text = CompanyData.Name;
            CompanyName.SetBounds(250, 10, 230, 20);

            Label AddressLabel = new();
            AddressLabel.Text = "Address:";
            AddressLabel.SetBounds(10, 40, 230, 20);

            Label Address = new();
            Address.Text = CompanyData.Address;
            Address.SetBounds(250, 40, 230, 20);

            DataGridView BankDetails = new();
            BankDetails.DataSource = null;
            if (CompanyData.BankDetails.Count > 0) { BankDetails.DataSource = CompanyData.BankDetails; }
            BankDetails.Columns.AddRange(new DataGridViewColumn[] { BankAccount, BankNumber, BankName });
            BankDetails.RowHeadersVisible = false;
            BankDetails.RowTemplate.Height = 20;
            BankDetails.AutoGenerateColumns = false;
            BankDetails.EditMode = DataGridViewEditMode.EditProgrammatically;
            SetDoubleBuffer(BankDetails, true);
            BankDetails.SetBounds(10, 70, 470, 80);

            System.Windows.Forms.Button button = new();
            button.Text = "Add Bank";
            inputBox.AcceptButton = button;
            button.SetBounds(200, 165, 100, 40);

            inputBox.Controls.Add(CompanyNameLabel);
            inputBox.Controls.Add(CompanyName);
            inputBox.Controls.Add(AddressLabel);
            inputBox.Controls.Add(Address);
            inputBox.Controls.Add(BankDetails);
            inputBox.Controls.Add(button);

            //inputBox.FormClosing += new FormClosingEventHandler(CompanyDetailsConfirm);

            inputBox.Show();

            button.Click += (s, e) =>
            {
                BankDetails.DataSource = null;
                BankDetails.DataSource = AddCompanyBank(CompanyData).BankDetails;
                BankDetails.Refresh();
            };

            BankDetails.CellDoubleClick += (s, e) =>
            {
                EditBankDetails(s!, e, CompanyData);
            };
        }

        private void CompanyDetailsConfirm(object sender, FormClosingEventArgs e)
        {
            DialogResult dialogResult = MessageBox.Show("You will require a pass key to make further changes. Confirm?", "Are you sure?", MessageBoxButtons.YesNo);
            if(dialogResult == DialogResult.No)
            {
                e.Cancel = true;
            }
        }

        private void ClearAllButton_Click(object sender, EventArgs e)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            Directory.CreateDirectory(Paths.Archive + "/");
            if (settings.AutoArchive) { File.WriteAllText($"{Paths.Archive}/Trade-{DateTime.Now:yyyy-MM-dd-HH-mm}.json", File.ReadAllText(Paths.TradeData)); }
            List<TradeData> tradeData = new();
            WriteAsJson(Paths.TradeData, tradeData);
            RefreshDataGridView();
        }

        private void Archive_Click(object sender, EventArgs e)
        {
            Directory.CreateDirectory(Paths.Archive);
            string[] FilePath = SelectFile($"{Paths.Archive}\\", "Json Files (*.json) | *.json", true);

            if (FilePath[0] == "") { return; }

            Form inputBox = new()
            {
                Text = "Are you sure?",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 420,
                Height = 150
            };

            Label Question = new();
            Question.Text = "Open the file and delete existing data?";
            Question.SetBounds(10, 20, 380, 20);

            System.Windows.Forms.Button Yes = new();
            Yes.Text = "Yes";
            Yes.DialogResult = DialogResult.Yes;
            Yes.SetBounds(25, 60, 100, 35);

            System.Windows.Forms.Button Save = new();
            Save.Text = "Save";
            Save.DialogResult = DialogResult.Continue;
            Save.SetBounds(150, 60, 100, 35);

            System.Windows.Forms.Button No = new();
            No.Text = "Cancel";
            No.DialogResult = DialogResult.No;
            No.SetBounds(275, 60, 100, 35);

            inputBox.Controls.Add(Question);
            inputBox.Controls.Add(Yes);
            inputBox.Controls.Add(No);
            inputBox.Controls.Add(Save);

            DialogResult result = inputBox.ShowDialog();
            if (result == DialogResult.No) { return; }

            else
            {
                try
                {
                    List<TradeData> TradeList = ConvertJsonToObject<List<TradeData>>(FilePath[0])!;
                    for (int i = 1; i < FilePath.Length; i++)
                    {
                        TradeList = TradeList.Concat((List<TradeData>)ConvertJsonToObject<List<TradeData>>(FilePath[i])!).ToList();
                    }
                    if (result == DialogResult.Continue) { File.WriteAllText($"{Paths.Archive}/Trade-{DateTime.Now:yyyy-MM-dd-HH-mm}.json", File.ReadAllText(Paths.TradeData)); }
                    File.WriteAllText(Paths.TradeData, JsonConvert.SerializeObject(TradeList));
                }
                catch (Exception ex) { MessageBox.Show("An error occured: " + ex); }
                RefreshDataGridView();
            }
        }

        private void SaveButton_Click(object sender, EventArgs e)
        {
            Directory.CreateDirectory(Paths.Archive);
            var dlg = new SaveFileDialog()
            {
                Filter = "Trade Data|*.json",
                Title = "Save Trade Data",
                InitialDirectory = Path.GetFullPath($"{Paths.Archive}\\"),
                FileName = $"Trade-{DateTime.Now:yyyy-MM-dd-HH-mm}"
            };

            if (dlg.ShowDialog() == DialogResult.OK && dlg.FileName != "")
            {
                File.WriteAllText(dlg.FileName, File.ReadAllText(Paths.TradeData));
            }
        }

        private void ReadExcel_Click(object sender, EventArgs e)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            string[] FilePath = SelectFile(settings.ExcelPath, "Excel Spreadsheets (*.xlsx) | *.xlsx", true);
            for (int i = 0; i < FilePath.Length; i++)
            {
                if (FilePath[i] == "") { continue; }
                FileInfo existingFile = new(FilePath[i]);
                using ExcelPackage package = new(existingFile);
                for (int j = 0; j < package.Workbook.Worksheets.Count; j++)
                {
                    string header = package.Workbook.Worksheets[j].Cells[1, 1].GetValue<string>();
                    if (header == null) { continue; }
                    header = Regex.Replace(header, @"\s", "");
                    if (string.Equals(header, "BUY", StringComparison.CurrentCultureIgnoreCase))
                    {
                        AddExcelData(package.Workbook.Worksheets[j], true);
                    }
                    else if (string.Equals(header, "SELL", StringComparison.CurrentCultureIgnoreCase))
                    {
                        AddExcelData(package.Workbook.Worksheets[j], false);
                    }
                }
            }
        }

        private void Settings_Click(object sender, EventArgs e)
        {
            Form3 settings = new();
            settings.Show();
        }

        private void CompileButton_Click(object sender, EventArgs e)
        {
            Form InputBox = new()
            {
                Text = "Compile",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 540,
                Height = 230
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Transaction Date:";
            TransactionDateLabel.SetBounds(10, 10, 230, 25);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Now;
            TransactionDate.SetBounds(250, 10, 230, 30);

            Label DueDateLabel = new();
            DueDateLabel.Text = "Due Date:";
            DueDateLabel.SetBounds(10, 40, 230, 20);

            DateTimePicker DueDate = new();
            DueDate.Value = DateTime.Today.AddDays(2);
            if (DueDate.Value.DayOfWeek == DayOfWeek.Saturday || DueDate.Value.DayOfWeek == DayOfWeek.Sunday) { DueDate.Value = DueDate.Value.AddDays(2); }
            DueDate.SetBounds(250, 40, 230, 30);

            Label CustomerCodeLabel = new();
            CustomerCodeLabel.Text = "Customer Code";
            CustomerCodeLabel.SetBounds(10, 70, 230, 30);

            System.Windows.Forms.ComboBox CustomerCode = new();
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            for (int i = 0; i < CustomerInfoList.Count; i++)
            {
                string temp = CustomerInfoList[i].CustomerCode!;
                CustomerCodeList.Add(temp);
            }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.SetBounds(250, 70, 230, 20);

            Label MateraiLabel = new();
            MateraiLabel.Text = "Materai:";
            MateraiLabel.SetBounds(10, 100, 230, 30);

            CheckBox Materai = new();
            Materai.Checked = CustomerInfoList[0].Materai;
            Materai.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button Compile = new();
            InputBox.AcceptButton = Compile;
            Compile.Text = "Compile";
            Compile.DialogResult = DialogResult.OK;
            Compile.SetBounds(200, 135, 110, 40);

            InputBox.Controls.Add(TransactionDateLabel);
            InputBox.Controls.Add(TransactionDate);
            InputBox.Controls.Add(DueDateLabel);
            InputBox.Controls.Add(DueDate);
            InputBox.Controls.Add(CustomerCodeLabel);
            InputBox.Controls.Add(CustomerCode);
            InputBox.Controls.Add(MateraiLabel);
            InputBox.Controls.Add(Materai);
            InputBox.Controls.Add(Compile);

            InputBox.KeyDown += CloseWhenEscaped;
            CustomerCode.SelectedIndexChanged += (s, e) => { Materai.Checked = CustomerInfoList[CustomerCode.SelectedIndex].Materai; };

            if (InputBox.ShowDialog() == DialogResult.OK)
            {
                CreateTradeConfirmationPDF(TransactionDate.Value.ToString("dddd, dd MMMM yyyy"), DueDate.Value.ToString("dddd, dd MMMM yyyy"), CustomerCode.SelectedIndex, Materai.Checked);
            }
        }


        private void DailyReportDropdown_Committed(object sender, EventArgs e)
        {
            ComboBox comboBox = (ComboBox)sender;
            switch (comboBox.SelectedIndex)
            {
                case 0:
                    DailyReportBalance();
                    break;
                case 1:
                    DailyReportBalance(true);
                    break;
                case 2:
                    DailyReportCashflowCompile();
                    break;
                case 3:
                    DailyReportStockCompile();
                    break;
                case 4:
                    DailyReportCashflowCompile(true);
                    break;
                case 5:
                    DailyReportStockCompile(true);
                    break;
                case 6:
                    ShowBrokerageTracker();
                    break;
                case 7:
                    ShowCustomerTracker();
                    break;
                case 8:
                    ShowPersonelTracker();
                    break;
                case 9:
                    UndoBrokerageTracker();
                    break;
                case 10:
                    UndoCustomerTracker();
                    break;
                case 11:
                    UndoPersonelTracker();
                    break;
                case 12:
                    ShowDepositCustomerPopup(true);
                    break;
                case 13: 
                    ShowDepositCustomerPopup(false);
                    break;
                case 14:
                    ShowDepositBrokeragePopup(true);
                    break;
                case 15:
                    ShowDepositBrokeragePopup(false);
                    break;
                case 16:
                    CustomReport(DailyReportStockCompileNew(), DailyReportCashflowCompileNew());
                    break;
                case 17:
                    ShowCurrentAccountForm();
                    break;
                default:
                    MessageBox.Show("Error: Function not available!");
                    break;
            }

            comboBox.SelectedIndex = 0;
        }

        private void MonthlyReportDropdown_Committed(object sender, EventArgs e)
        {
            ComboBox comboBox = (ComboBox)sender;
            switch (comboBox.SelectedIndex)
            {
                case 0:
                    ShowMonthlyCompileForm();
                    break;
                case 1:
                    TradingSummary();
                    break;
                case 2:
                    ShowDailyReportData();
                    break;
                default:
                    MessageBox.Show("Error: Function not available!");
                    break;
            }

            comboBox.SelectedIndex = 0;
        }

        private void FrontEndDropdown_Committed(object sender, EventArgs e)
        {
            ComboBox comboBox = (ComboBox)sender;
            switch (comboBox.SelectedIndex)
            {
                case 0:
                    ShowDailyReportForm();
                    break;
                case 1:
                    DailyReportFrontCashflow();
                    break;
                default:
                    MessageBox.Show("Error: Function not available!");
                    break;
            }

            comboBox.SelectedIndex = 0;
        }

        private void MainFormComboBox_Dropdown(object sender, EventArgs e)
        {
            ComboBox comboBox = (ComboBox)sender;
            object[] listItems = new object[comboBox.Items.Count - 1];
            for (int i = 0; i < listItems.Length; i++)
            {
                listItems[i] = comboBox.Items[i + 1];
            }
            comboBox.Items.Clear();
            comboBox.Items.AddRange(listItems);
        }

        private void MainFormComboBox_DropdownClosed(object sender, EventArgs e)
        {
            ComboBox comboBox = (ComboBox)sender;
            object[] listItems = new object[comboBox.Items.Count + 1];
            for (int i = 1; i < listItems.Length; i++)
            {
                listItems[i] = comboBox.Items[i - 1];
            }
            switch (comboBox.Name)
            {
                case "comboBox1":
                    listItems[0] = "Daily Report";
                    break;
                case "comboBox2":
                    listItems[0] = "Monthly Report";
                    break;
                case "comboBox3":
                    listItems[0] = "Front End";
                    break;
                default:
                    MessageBox.Show("Error: No ComboBox Found");
                    break;
            }
            comboBox.Items.Clear();
            comboBox.Items.AddRange(listItems);
            comboBox.SelectedIndex = 0;
        }

        //Method for creating TC back

        void CreateTradeConfirmationPDF(string TransactionDate = "", string DueDate = "", int Index = 0, bool Materai = false)
        {
            //Create PDF Document
            //Default size is 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Verdana", 14, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            //Caches value total for summation
            long _TotalGrossBuy = 0;
            long _TotalGrossSell = 0;
            double _TotalBrokerageFee = 0;
            double _TotalNetBuy = 0;
            double _TotalNetSell = 0;

            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            CustomerInfo CustomerData = CustomerInfoList[Index];
            CompanyData CompanyData = parseCompanyData();

            //Margin of 25 on all sides (Buttom margin is reduced to 10 to better fit summation)

            //Draws box for materai
            /*gfx.DrawRectangle(XPens.Black, new XRect(437, 25, 150, 20));
            gfx.DrawRectangle(XPens.Black, new XRect(437, 45, 150, 30));
            gfx.DrawString("BEA MATERAI LUNAS", font2, XBrushes.Black,
            new XRect(437, 25, 150, 20), XStringFormats.Center);
            gfx.DrawString("Rp. 10.000,-", font2, XBrushes.Black,
            new XRect(437, 45, 150, 30), XStringFormats.Center);*/

            //gfx.DrawImage(XImage.FromFile(Paths.Images + "/Logo.png"), 459, 25, 128, 78.8);

            //Find the trade data corresponding to the customer
            List<TradeData> tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeList.Count < 1) { MessageBox.Show("Data not found"); return; }
            tradeList = tradeList.FindAll(a => a.CustomerCode == CustomerData.CustomerCode);
            tradeList = tradeList.OrderBy(a => a.BSString).ThenBy(a => a.ShareName).ThenBy(a => a.Price).ToList();
            tradeList = ReconcileList(tradeList);
            List<TradeData> CustomerBuyList = tradeList.FindAll(a => a.BSString == "Buy");
            List<TradeData> CustomerSellList = tradeList.FindAll(a => a.BSString == "Sell");
            if (tradeList.Count < 1) { return; }

            int y = 250;
            long TotalGrossBuy = 0;
            double TotalFeeBuy = 0;
            long TotalGrossSell = 0;
            double TotalFeeSell = 0;

            DrawSpecimen(document, gfx);
            DrawHeader();
            DrawGridHeader("BUY INVOICE");
            DrawBodyBuy();
            DrawGridHeader("SELL INVOICE");
            DrawBodySell();
            DrawSummationAndFooter();
            SaveFile();

            void DrawHeader()
            {
                gfx.DrawString(CompanyData.Name, font1, XBrushes.Black,
                new XRect(25, 25, 400, 18), XStringFormats.CenterLeft);
                List<string> Address = CompanyData.Address!.Split(";").Select(element => element.Trim()).ToList();
                int LineCount = (Address.Count > 3) ? 3 : Address.Count;
                for (int i = 0; i < LineCount; i++)
                {
                    gfx.DrawString(Address[i], font1, XBrushes.Black,
                    new XRect(25, 43 + (i * 18), 400, 18), XStringFormats.CenterLeft);
                }

                gfx.DrawString("Trade Confirmation", font3, XBrushes.Black,
                new XRect(0, 120, page.Width, 30), XStringFormats.Center);

                gfx.DrawString($"{CustomerData.CustomerCode} - {CustomerData.CustomerName}", font2, XBrushes.Black,
                new XRect(25, 160, 300, 13), XStringFormats.CenterLeft);
                List<string> CustomerAddress = CustomerData.Address!.Split(";").Select(element => element.Trim()).ToList();
                int CustomerAddressLine = (CustomerAddress.Count > 3) ? 3 : CustomerAddress.Count;
                for (int i = 0; i < CustomerAddressLine; i++)
                {
                    gfx.DrawString(CustomerAddress[i], font2, XBrushes.Black,
                    new XRect(25, 173 + (i * 13), 400, 13), XStringFormats.CenterLeft);
                }
                gfx.DrawString($"{CustomerData.EmailAddress}", font2, XBrushes.Black,
                new XRect(25, 173 + (CustomerAddressLine * 13), 300, 13), XStringFormats.CenterLeft);
                gfx.DrawString($"{CustomerData.Phone}", font2, XBrushes.Black,
                new XRect(25, 186 + (CustomerAddressLine * 13), 300, 13), XStringFormats.CenterLeft);

                gfx.DrawString("Transaction Date", font2, XBrushes.Black,
                new XRect(372, 160, 70, 13), XStringFormats.CenterLeft);
                gfx.DrawString("Due Date", font2, XBrushes.Black,
                new XRect(372, 173, 70, 13), XStringFormats.CenterLeft);
                gfx.DrawString("Currency", font2, XBrushes.Black,
                new XRect(372, 186, 70, 13), XStringFormats.CenterLeft);
                gfx.DrawString("Office", font2, XBrushes.Black,
                new XRect(372, 199, 70, 13), XStringFormats.CenterLeft);
                gfx.DrawString("Sales Person", font2, XBrushes.Black,
                new XRect(372, 212, 70, 13), XStringFormats.CenterLeft);

                gfx.DrawString($": {TransactionDate}", font2, XBrushes.Black,
                new XRect(442, 160, 145, 13), XStringFormats.CenterLeft);
                gfx.DrawString($": {DueDate}", font2, XBrushes.Black,
                new XRect(442, 173, 145, 13), XStringFormats.CenterLeft);
                gfx.DrawString($": {CustomerData.Currency}", font2, XBrushes.Black,
                new XRect(442, 186, 145, 13), XStringFormats.CenterLeft);
                gfx.DrawString($": {CustomerData.Office}", font2, XBrushes.Black,
                new XRect(442, 199, 145, 13), XStringFormats.CenterLeft);
                gfx.DrawString($": {CustomerData.SalesPerson}", font2, XBrushes.Black,
                new XRect(442, 212, 145, 13), XStringFormats.CenterLeft);

                gfx.DrawLine(XPens.Black, 25, 247, 587, 245);
                gfx.DrawLine(XPens.Black, 25, 250, 587, 250);
            }

            void DrawBodyBuy()
            {
                if (CustomerBuyList.Count == 0) { DrawTotal(true); return; }
                for (int i = 0; i < CustomerBuyList.Count; i++)
                {
                    if (i >= 27) { NewPage(); } //Creates a new page if space has run out
                    DrawGridBody(i, true);
                }
                if (y >= 690) { NewPage(); }
                DrawTotal(true); y += 20;
            }

            void DrawBodySell()
            {
                if (CustomerSellList.Count == 0) { DrawTotal(false); return; }
                int MaxItem = (729 - y) / 15;
                int j = 0;
                for (int i = 0; i < CustomerSellList.Count; i++)
                {
                    if (j >= MaxItem) { NewPage(); j = 0; MaxItem = 27; } //Creates a new page if space has run out
                    DrawGridBody(i, false);
                    j++;
                }
                DrawTotal(false);
            }

            void DrawGridHeader(string title)
            {
                gfx.DrawString(title, font1, XBrushes.Black,
                new XRect(25, y, 500, 18), XStringFormats.CenterLeft);
                gfx.DrawLine(XPens.Black, 25, y + 20, 587, y + 20);
                gfx.DrawString("No.", font2, XBrushes.Black,
                new XRect(25, y + 20, 25, 14), XStringFormats.Center);
                gfx.DrawString("Share Code", font2, XBrushes.Black,
                new XRect(50, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Market", font2, XBrushes.Black,
                new XRect(100, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Price", font2, XBrushes.Black,
                new XRect(150, y + 20, 50 - 10, 14), XStringFormats.Center);
                gfx.DrawString("Quantity(Lot)", font2, XBrushes.Black,
                new XRect(200, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Quantity(Share)", font2, XBrushes.Black,
                new XRect(250, y + 20, 75, 14), XStringFormats.Center);
                gfx.DrawString("Gross Amount", font2, XBrushes.Black,
                new XRect(325, y + 20, 90, 14), XStringFormats.Center);
                gfx.DrawString("Brokerage Fee", font2, XBrushes.Black,
                new XRect(415, y + 20, 75, 14), XStringFormats.Center);
                gfx.DrawString("Net Amount", font2, XBrushes.Black,
                new XRect(490, y + 20, 97, 14), XStringFormats.Center);
                y += 35;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
            }

            void DrawGridBody(int i, bool BuyOrSell) //Buy is true, Sell is false
            {
                int RightMargin = 10;
                int LeftMargin = 10;
                decimal fee;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                long ShareQty = (CustomerBSList[i].Market == "Negosiasi") ? CustomerBSList[i].Qty : CustomerBSList[i].Qty * 100;
                fee = BuyOrSell ? Convert.ToDecimal(CustomerData.BuyFee) / 100 : Convert.ToDecimal(CustomerData.SellFee) / 100;

                gfx.DrawString(Convert.ToString(i + 1), font2, XBrushes.Black,
                new XRect(25, y, 25, 14), XStringFormats.Center);
                gfx.DrawString(CustomerBSList[i].ShareName, font2, XBrushes.Black,
                new XRect(50 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfx.DrawString(CustomerBSList[i].Market, font2, XBrushes.Black,
                new XRect(100 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfx.DrawString($"{CustomerBSList[i].Price:n0}", font2, XBrushes.Black,
                new XRect(150, y, 50 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                string QtyLotAsString = ((Convert.ToDecimal(ShareQty) / 100) % 1 == 0) ? $"{Convert.ToDecimal(ShareQty) / 100:n0}" : $"{Convert.ToDecimal(ShareQty) / 100:n2}";
                gfx.DrawString(QtyLotAsString, font2, XBrushes.Black,
                new XRect(200, y, 50 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{ShareQty:n0}", font2, XBrushes.Black,
                new XRect(250, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty * fee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                fee = (BuyOrSell) ? fee : -fee;
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty * (1 + fee):n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                y += 15;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);

                TotalGrossBuy += CustomerBSList[i].Price * ShareQty * Convert.ToInt16(BuyOrSell);
                TotalFeeBuy += Convert.ToDouble(CustomerBSList[i].Price * ShareQty * Math.Abs(fee)) * Convert.ToInt16(BuyOrSell);
                TotalGrossSell += CustomerBSList[i].Price * ShareQty * Convert.ToInt16(!BuyOrSell);
                TotalFeeSell += Convert.ToDouble(CustomerBSList[i].Price * ShareQty * Math.Abs(fee)) * Convert.ToInt16(!BuyOrSell);
            }

            void DrawTotal(bool BuyOrSell)
            {
                int RightMargin = 10;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                gfx.DrawString("Total", font2, XBrushes.Black,
                new XRect(25, y, 265, 14), XStringFormats.Center);
                long TotalGrossValue = BuyOrSell ? TotalGrossBuy : TotalGrossSell;
                double TotalBrokerageFee = BuyOrSell ? TotalFeeBuy : TotalFeeSell;
                double TotalNetAmount = BuyOrSell ? TotalGrossBuy + TotalFeeBuy : TotalGrossSell - TotalFeeSell;
                gfx.DrawString($"{TotalGrossValue:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalNetAmount:n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                y += 15;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);

                //Caches value total for summation
                if (BuyOrSell) { _TotalGrossBuy = TotalGrossValue; _TotalNetBuy = TotalNetAmount; }
                else { _TotalGrossSell = TotalGrossValue; _TotalNetSell = TotalNetAmount; }
                _TotalBrokerageFee += Convert.ToInt64(TotalBrokerageFee);
            }

            void NewPage()
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(document, gfx);
                y = 15;
            }

            void DrawSummationAndFooter()
            {
                y += 10; //Top margin
                int LineHeight = 15;
                if (y >= 744 - 11 * LineHeight) { NewPage(); }

                //Calculation for materai
                int MateraiHeight = 0;
                int MateraiPrice = 0;
                if (Materai)
                {
                    Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                    MateraiHeight = 15;
                    string BrokerageTested = "";
                    tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
                    tradeList = tradeList.FindAll(a => a.CustomerCode == CustomerData.CustomerCode);
                    tradeList = SortList(tradeList, "Brokerage");
                    int LotOrShare = (tradeList[0].Market == "Negosiasi") ? 1 : 100;
                    long GrossFeePerBrokerage = tradeList[0].Price * tradeList[0].Qty * LotOrShare;
                    if (GrossFeePerBrokerage > 10000000 && tradeList[0].Brokerage.Length < 5) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = tradeList[0].Brokerage; }
                    for (int i = 1; i < tradeList.Count; i++)
                    {
                        if (tradeList[i].Brokerage == BrokerageTested /* || tradeList[i].Brokerage.Length >= 5 */) { continue; }
                        LotOrShare = (tradeList[i].Market == "Negosiasi") ? 1 : 100;
                        if (tradeList[i].Brokerage == tradeList[i - 1].Brokerage) { GrossFeePerBrokerage += tradeList[i].Price * tradeList[i].Qty * LotOrShare; }
                        else { GrossFeePerBrokerage = tradeList[i].Price * tradeList[i].Qty * LotOrShare; }
                        if ((GrossFeePerBrokerage > 10000000 || settings.AlwaysApplyMaterai) && tradeList[i].Brokerage.Length < 5) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = tradeList[i].Brokerage; GrossFeePerBrokerage = 0; }
                    }

                    gfx.DrawString($"Materai", font2, XBrushes.Black,
                    new XRect(325, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                    gfx.DrawString($"{MateraiPrice:n0}", font2, XBrushes.Black,
                    new XRect(456, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                }

                long TotalGrossAmount = _TotalGrossBuy - _TotalGrossSell;
                double TotalBrokerageFee = Math.Round(_TotalBrokerageFee);
                double TotalNetAmount = Math.Round(_TotalNetBuy - _TotalNetSell + MateraiPrice);

                bool BuyOrSell = TotalNetAmount > 0;
                string UsOrYou = BuyOrSell ? "US" : "YOU";
                string? BankAccount = BuyOrSell ? CustomerData.BankDetail.BankAccount : CustomerData.RekeningBank;
                string? BankNo = BuyOrSell ? CustomerData.BankDetail.BankNumber : CustomerData.RekeningNumber;
                string? BankName = BuyOrSell ? CustomerData.BankDetail.BankName : CustomerData.RekeningName;
                string SignedGrossAmount = (TotalGrossAmount > 0) ? $"{TotalGrossAmount:n0}" : $"({Math.Abs(TotalGrossAmount):n0})";
                string SignedNetAmount = (TotalNetAmount > 0) ? $"{TotalNetAmount:n0}" : $"({Math.Abs(TotalNetAmount):n0})";

                gfx.DrawString("Total Gross Amount", font2, XBrushes.Black,
                new XRect(325, y, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(SignedGrossAmount, font2, XBrushes.Black,
                new XRect(456, y, 131, LineHeight), XStringFormats.CenterRight);
                gfx.DrawString("Total Brokerage Fee", font2, XBrushes.Black,
                new XRect(325, y + LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(456, y + LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                gfx.DrawLine(XPens.Black, 325, y + 2.5 * LineHeight + MateraiHeight, 587, y + 2.5 * LineHeight + MateraiHeight);
                gfx.DrawString($"DUE AMOUNT TO {UsOrYou}", font2, XBrushes.Black,
                new XRect(325, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(SignedNetAmount, font2, XBrushes.Black,
                new XRect(456, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterRight);

                if (BankAccount == null || BankNo == null || BankName == null)
                {
                    MessageBox.Show("User data not found."); return;
                }

                gfx.DrawString("Shares must be delivered to us not later then", font2, XBrushes.Black,
                new XRect(25, y, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(DueDate, font2, XBrushes.Black,
                new XRect(25, y + LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                /*gfx.DrawString("Please transfer due amount to:", font2, XBrushes.Black,
                new XRect(25, y + 2 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(BankAccount, font2, XBrushes.Black,
                new XRect(25, y + 3 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(BankNo, font2, XBrushes.Black,
                new XRect(25, y + 4 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"A/n. {BankName}", font2, XBrushes.Black,
                new XRect(25, y + 5 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"For effective value date {DueDate}", font2, XBrushes.Black,
                new XRect(25, y + 6 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);*/
                gfx.DrawString("Penalty 24,00 % per annum from the due will be charged for any delayed payment.", font2, XBrushes.Black,
                new XRect(25, y + 8 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString("This statement is taken to be correct if no error reported within 24 hours.", font2, XBrushes.Black,
                new XRect(25, y + 9 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString("This is a computer generate invoice.", font2, XBrushes.Black,
                new XRect(25, y + 10 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
            }

            void SaveFile()
            {
                //Specify file name of the PDF file
                string filename = $"TC-{tradeList[0].CustomerCode}-{DateTime.Now:yyyy-MM-dd-HH-mm}.pdf";
                //Save PDF File
                Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                if (!settings.AutoSavePDF)
                {
                    try
                    {
                        var dlg = new SaveFileDialog()
                        {
                            Filter = "PDF File|*.pdf",
                            Title = "Save PDF",
                            InitialDirectory = Path.GetFullPath(settings.PdfPath),
                            FileName = filename
                        };

                        if (dlg.ShowDialog() == DialogResult.OK && dlg.FileName != "")
                        {
                            filename = Path.GetFullPath(dlg.FileName);
                            document.Save(filename);
                        }

                        else { return; }
                    }
                    catch
                    {
                        MessageBox.Show("Error: Unable to save file\nPlease check the PDF Path in the settings menu and try again"); return;
                    }
                    //Load PDF File for viewing
                    Process.Start(new ProcessStartInfo(filename) { UseShellExecute = true });
                }
                else
                {
                    try
                    {
                        document.Save($"{settings.PdfPath}\\{filename}");
                    }
                    catch
                    {
                        MessageBox.Show("Error: Unable to save file\nPlease check the PDF Path in the settings menu and try again"); return;
                    }
                    //Load PDF File for viewing
                    Process.Start(new ProcessStartInfo($"{settings.PdfPath}\\{filename}") { UseShellExecute = true });
                }
            }
        }
        void CreateTradeConfirmationPage(PdfDocument document, string customerCode, string TransactionDate = "", string DueDate = "", bool Materai = false)  
        {
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Verdana", 14, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            //Caches value total for summation
            long _TotalGrossBuy = 0;
            long _TotalGrossSell = 0;
            double _TotalBrokerageFee = 0;
            double _TotalNetBuy = 0;
            double _TotalNetSell = 0;

            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            CompanyData CompanyData = parseCompanyData();

            //Margin of 25 on all sides (Buttom margin is reduced to 10 to better fit summation)

            //Draws box for materai
            /*gfx.DrawRectangle(XPens.Black, new XRect(437, 25, 150, 20));
            gfx.DrawRectangle(XPens.Black, new XRect(437, 45, 150, 30));
            gfx.DrawString("BEA MATERAI LUNAS", font2, XBrushes.Black,
            new XRect(437, 25, 150, 20), XStringFormats.Center);
            gfx.DrawString("Rp. 10.000,-", font2, XBrushes.Black,
            new XRect(437, 45, 150, 30), XStringFormats.Center);*/

            //gfx.DrawImage(XImage.FromFile(Paths.Images + "/Logo.png"), 459, 25, 128, 78.8);

            //Find the trade data corresponding to the customer
            List<TradeData> tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            List<CustomerInfo> customerInfos = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            if (tradeList.Count < 1) { MessageBox.Show("Data not found"); return; }
            tradeList = tradeList.FindAll(a => a.CustomerCode == customerCode);
            tradeList = tradeList.OrderBy(a => a.BSString).ThenBy(a => a.Price).ToList();
            tradeList = ReconcileList(tradeList);
            List<TradeData> CustomerBuyList = tradeList.FindAll(a => a.BSString == "Buy");
            List<TradeData> CustomerSellList = tradeList.FindAll(a => a.BSString == "Sell");
            if (tradeList.Count < 1) { return; }

            int y = 150;
            long TotalGrossBuy = 0;
            double TotalFeeBuy = 0;
            long TotalGrossSell = 0;
            double TotalFeeSell = 0;

            DrawSpecimen(document, gfx);
            DrawHeader();
            DrawGridHeader("BUY INVOICE");
            DrawBodyBuy();
            DrawGridHeader("SELL INVOICE");
            DrawBodySell();
            DrawSummationAndFooter();

            void DrawHeader()
            {
                gfx.DrawString(CompanyData.Name, font1, XBrushes.Black,
                new XRect(25, 25, 400, 18), XStringFormats.CenterLeft);
                List<string> Address = CompanyData.Address!.Split(";").Select(element => element.Trim()).ToList();
                int LineCount = (Address.Count > 3) ? 3 : Address.Count;
                for (int i = 0; i < LineCount; i++)
                {
                    gfx.DrawString(Address[i], font1, XBrushes.Black,
                    new XRect(25, 43 + (i * 18), 400, 18), XStringFormats.CenterLeft);
                }

                gfx.DrawString("Trade Confirmation", font3, XBrushes.Black,
                new XRect(0, 50, page.Width, 30), XStringFormats.Center);

                gfx.DrawString("Transaction Date", font2, XBrushes.Black,
                new XRect(25, 90, 70, 13), XStringFormats.CenterLeft);
                gfx.DrawString("Due Date", font2, XBrushes.Black,
                new XRect(25, 103, 70, 13), XStringFormats.CenterLeft);

                gfx.DrawString($": {TransactionDate}", font2, XBrushes.Black,
                new XRect(95, 90, 145, 13), XStringFormats.CenterLeft);
                gfx.DrawString($": {DueDate}", font2, XBrushes.Black,
                new XRect(95, 103, 145, 13), XStringFormats.CenterLeft);

                gfx.DrawLine(XPens.Black, 25, 147, 587, 147);
                gfx.DrawLine(XPens.Black, 25, 150, 587, 150);
            }

            void DrawBodyBuy()
            {
                if (CustomerBuyList.Count == 0) { DrawTotal(true); return; }
                for (int i = 0; i < CustomerBuyList.Count; i++)
                {
                    if (i >= 27) { NewPage(); } //Creates a new page if space has run out
                    DrawGridBody(i, true);
                }
                if (y >= 690) { NewPage(); }
                DrawTotal(true); y += 20;
            }

            void DrawBodySell()
            {
                if (CustomerSellList.Count == 0) { DrawTotal(false); return; }
                int MaxItem = (729 - y) / 15;
                for (int i = 0; i < CustomerSellList.Count; i++)
                {
                    if (i >= MaxItem) { NewPage(); } //Creates a new page if space has run out
                    DrawGridBody(i, false);
                }
                DrawTotal(false);
            }

            void DrawGridHeader(string title)
            {
                gfx.DrawString(title, font1, XBrushes.Black,
                new XRect(25, y, 500, 18), XStringFormats.CenterLeft);
                gfx.DrawLine(XPens.Black, 25, y + 20, 587, y + 20);
                gfx.DrawString("No.", font2, XBrushes.Black,
                new XRect(25, y + 20, 25, 14), XStringFormats.Center);
                gfx.DrawString("Share Code", font2, XBrushes.Black,
                new XRect(50, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Market", font2, XBrushes.Black,
                new XRect(100, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Price", font2, XBrushes.Black,
                new XRect(150, y + 20, 50 - 10, 14), XStringFormats.Center);
                gfx.DrawString("Quantity(Lot)", font2, XBrushes.Black,
                new XRect(200, y + 20, 50, 14), XStringFormats.Center);
                gfx.DrawString("Quantity(Share)", font2, XBrushes.Black,
                new XRect(250, y + 20, 75, 14), XStringFormats.Center);
                gfx.DrawString("Gross Amount", font2, XBrushes.Black,
                new XRect(325, y + 20, 90, 14), XStringFormats.Center);
                gfx.DrawString("Brokerage Fee", font2, XBrushes.Black,
                new XRect(415, y + 20, 75, 14), XStringFormats.Center);
                gfx.DrawString("Net Amount", font2, XBrushes.Black,
                new XRect(490, y + 20, 97, 14), XStringFormats.Center);
                y += 35;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
            }

            void DrawGridBody(int i, bool BuyOrSell) //Buy is true, Sell is false
            {
                int RightMargin = 10;
                int LeftMargin = 10;
                decimal fee;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                long ShareQty = (CustomerBSList[i].Market == "Negosiasi") ? CustomerBSList[i].Qty : CustomerBSList[i].Qty * 100;
                CustomerInfo CustomerData = customerInfos.Find(a => a.CustomerCode == CustomerBSList[i].CustomerCode) ?? new() { BuyFee = 0, SellFee = 0 };
                fee = BuyOrSell ? Convert.ToDecimal(CustomerData.BuyFee) / 100 : Convert.ToDecimal(CustomerData.SellFee) / 100;

                gfx.DrawString(Convert.ToString(i + 1), font2, XBrushes.Black,
                new XRect(25, y, 25, 14), XStringFormats.Center);
                gfx.DrawString(CustomerBSList[i].ShareName, font2, XBrushes.Black,
                new XRect(50 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfx.DrawString(CustomerBSList[i].Market, font2, XBrushes.Black,
                new XRect(100 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfx.DrawString($"{CustomerBSList[i].Price:n0}", font2, XBrushes.Black,
                new XRect(150, y, 50 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                string QtyLotAsString = ((Convert.ToDecimal(ShareQty) / 100) % 1 == 0) ? $"{Convert.ToDecimal(ShareQty) / 100:n0}" : $"{Convert.ToDecimal(ShareQty) / 100:n2}";
                gfx.DrawString(QtyLotAsString, font2, XBrushes.Black,
                new XRect(200, y, 50 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{ShareQty:n0}", font2, XBrushes.Black,
                new XRect(250, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty * fee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                fee = (BuyOrSell) ? fee : -fee;
                gfx.DrawString($"{CustomerBSList[i].Price * ShareQty * (1 + fee):n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                y += 15;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);

                TotalGrossBuy += CustomerBSList[i].Price * ShareQty * Convert.ToInt16(BuyOrSell);
                TotalFeeBuy += Convert.ToDouble(CustomerBSList[i].Price * ShareQty * Math.Abs(fee)) * Convert.ToInt16(BuyOrSell);
                TotalGrossSell += CustomerBSList[i].Price * ShareQty * Convert.ToInt16(!BuyOrSell);
                TotalFeeSell += Convert.ToDouble(CustomerBSList[i].Price * ShareQty * Math.Abs(fee)) * Convert.ToInt16(!BuyOrSell);
            }

            void DrawTotal(bool BuyOrSell)
            {
                int RightMargin = 10;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                gfx.DrawString("Total", font2, XBrushes.Black,
                new XRect(25, y, 265, 14), XStringFormats.Center);
                long TotalGrossValue = BuyOrSell ? TotalGrossBuy : TotalGrossSell;
                double TotalBrokerageFee = BuyOrSell ? TotalFeeBuy : TotalFeeSell;
                double TotalNetAmount = BuyOrSell ? TotalGrossBuy + TotalFeeBuy : TotalGrossSell - TotalFeeSell;
                gfx.DrawString($"{TotalGrossValue:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalNetAmount:n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                y += 15;
                gfx.DrawLine(XPens.Black, 25, y, 587, y);

                //Caches value total for summation
                if (BuyOrSell) { _TotalGrossBuy = TotalGrossValue; _TotalNetBuy = TotalNetAmount; }
                else { _TotalGrossSell = TotalGrossValue; _TotalNetSell = TotalNetAmount; }
                _TotalBrokerageFee += Convert.ToInt64(TotalBrokerageFee);
            }

            void NewPage()
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(document, gfx);
                y = 15;
            }

            void DrawSummationAndFooter()
            {
                y += 10; //Top margin
                int LineHeight = 15;
                if (y >= 744 - 11 * LineHeight) { NewPage(); }

                //Calculation for materai
                int MateraiHeight = 0;
                int MateraiPrice = 0;
                if (Materai)
                {
                    Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                    MateraiHeight = 15;
                    string BrokerageTested = "";
                    tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
                    tradeList = tradeList.FindAll(a => a.CustomerCode == customerCode);
                    tradeList = SortList(tradeList, "Brokerage");
                    int LotOrShare = (tradeList[0].Market == "Negosiasi") ? 1 : 100;
                    long GrossFeePerBrokerage = tradeList[0].Price * tradeList[0].Qty * LotOrShare;
                    if (GrossFeePerBrokerage > 10000000 && tradeList[0].Brokerage.Length < 5) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = tradeList[0].Brokerage; }
                    for (int i = 1; i < tradeList.Count; i++)
                    {
                        if (tradeList[i].Brokerage == BrokerageTested /* || tradeList[i].Brokerage.Length >= 5 */) { continue; }
                        LotOrShare = (tradeList[i].Market == "Negosiasi") ? 1 : 100;
                        if (tradeList[i].Brokerage == tradeList[i - 1].Brokerage) { GrossFeePerBrokerage += tradeList[i].Price * tradeList[i].Qty * LotOrShare; }
                        else { GrossFeePerBrokerage = tradeList[i].Price * tradeList[i].Qty * LotOrShare; }
                        if ((GrossFeePerBrokerage > 10000000 || settings.AlwaysApplyMaterai) && tradeList[i].Brokerage.Length < 5) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = tradeList[i].Brokerage; GrossFeePerBrokerage = 0; }
                    }

                    gfx.DrawString($"Materai", font2, XBrushes.Black,
                    new XRect(325, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                    gfx.DrawString($"{MateraiPrice:n0}", font2, XBrushes.Black,
                    new XRect(456, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                }

                long TotalGrossAmount = _TotalGrossBuy - _TotalGrossSell;
                double TotalBrokerageFee = Math.Round(_TotalBrokerageFee);
                double TotalNetAmount = Math.Round(TotalGrossAmount + TotalBrokerageFee + MateraiPrice);

                bool BuyOrSell = TotalNetAmount > 0;
                string UsOrYou = BuyOrSell ? "US" : "YOU";
                string SignedGrossAmount = (TotalGrossAmount > 0) ? $"{TotalGrossAmount:n0}" : $"({Math.Abs(TotalGrossAmount):n0})";
                string SignedNetAmount = (TotalNetAmount > 0) ? $"{TotalNetAmount:n0}" : $"({Math.Abs(TotalNetAmount):n0})";

                gfx.DrawString("Total Gross Amount", font2, XBrushes.Black,
                new XRect(325, y, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(SignedGrossAmount, font2, XBrushes.Black,
                new XRect(456, y, 131, LineHeight), XStringFormats.CenterRight);
                gfx.DrawString("Total Brokerage Fee", font2, XBrushes.Black,
                new XRect(325, y + LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(456, y + LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                gfx.DrawLine(XPens.Black, 325, y + 2.5 * LineHeight + MateraiHeight, 587, y + 2.5 * LineHeight + MateraiHeight);
                gfx.DrawString($"DUE AMOUNT TO {UsOrYou}", font2, XBrushes.Black,
                new XRect(325, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(SignedNetAmount, font2, XBrushes.Black,
                new XRect(456, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterRight);

                gfx.DrawString("Shares must be delivered to us not later then", font2, XBrushes.Black,
                new XRect(25, y, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(DueDate, font2, XBrushes.Black,
                new XRect(25, y + LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                /*gfx.DrawString("Please transfer due amount to:", font2, XBrushes.Black,
                new XRect(25, y + 2 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(BankAccount, font2, XBrushes.Black,
                new XRect(25, y + 3 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString(BankNo, font2, XBrushes.Black,
                new XRect(25, y + 4 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"A/n. {BankName}", font2, XBrushes.Black,
                new XRect(25, y + 5 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString($"For effective value date {DueDate}", font2, XBrushes.Black,
                new XRect(25, y + 6 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);*/
                gfx.DrawString("Penalty 24,00 % per annum from the due will be charged for any delayed payment.", font2, XBrushes.Black,
                new XRect(25, y + 8 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString("This statement is taken to be correct if no error reported within 24 hours.", font2, XBrushes.Black,
                new XRect(25, y + 9 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfx.DrawString("This is a computer generate invoice.", font2, XBrushes.Black,
                new XRect(25, y + 10 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
            }
        }

        //Method for data grid view cell double click events

        private void DataGridView1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            // Check if the double-clicked column is the first column (index 0)
            if (e.ColumnIndex == 0 && e.RowIndex >= 0)
            {
                editRow(e.RowIndex);
            }

            if (e.RowIndex == -1 && e.ColumnIndex >= 1)
            {
                SortGrid(e.ColumnIndex);
            }

            void SortGrid(int col)
            {
                string[] array = { "CustomerCode", "Brokerage", "Market", "BSString", "ShareName", "Price", "Qty", "Value", "Fee" };
                string attribute = array[col - 1];
                List<TradeData> TradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
                List<TradeData> SortedList = SortList(TradeData, attribute, true);
                SortedList = (JsonConvert.SerializeObject(TradeData) == JsonConvert.SerializeObject(SortedList)) ? SortList(TradeData, attribute, false) : SortedList;
                SortedList = ReindexList(SortedList);
                WriteAsJson(Paths.TradeData, SortedList);
                RefreshDataGridView();
            }

            void editRow(int row)
            {
                List<TradeData> TradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);

                Form inputBox = new()
                {
                    Text = "Edit",
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    StartPosition = FormStartPosition.CenterScreen,
                    Width = 510,
                    Height = 325,
                    BackColor = (!TradeList[row].BS) ? Color.DarkRed : Color.ForestGreen,
                    Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                    ForeColor = Color.White,
                    MaximizeBox = false
                };

                inputBox.KeyPreview = true;
                inputBox.KeyDown += Edit_KeyDown;

                void Edit_KeyDown(object? sender, KeyEventArgs e)
                {
                    if (e.KeyCode == Keys.Escape)
                    {
                        inputBox.Close();
                    }
                }

                Label CodeLabel = new();
                CodeLabel.Text = "Customer Code:";
                CodeLabel.SetBounds(10, 10, 230, 20);

                System.Windows.Forms.ComboBox CustomerCode = new();
                CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
                List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                List<string> CustomerCodeList = new();
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); }
                CustomerCode.DataSource = CustomerCodeList;
                CustomerCode.SetBounds(250, 10, 230, 23);

                Label NameLabel = new();
                NameLabel.Text = "Customer Name:";
                NameLabel.SetBounds(10, 40, 230, 20);

                Label CustomerName = new();
                CustomerName.Text = TradeList[row].CustomerName;
                CustomerName.BackColor = Color.White;
                CustomerName.ForeColor = Color.Black;
                CustomerName.SetBounds(250, 40, 230, 20);


                Label BrokerageLabel = new();
                BrokerageLabel.Text = "Brokerage:";
                BrokerageLabel.SetBounds(10, 70, 230, 20);

                System.Windows.Forms.ComboBox Brokerage = new();
                Brokerage.DropDownStyle = ComboBoxStyle.DropDownList;
                List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
                List<string> BrokerageCodeList = new();
                for (int i = 0; i < BrokerageInfoList.Count; i++) { BrokerageCodeList.Add(BrokerageInfoList[i].BrokerageCode!); }
                Brokerage.DataSource = BrokerageCodeList;
                Brokerage.SetBounds(250, 70, 230, 20);

                Label MarketLabel = new();
                MarketLabel.Text = "Market:";
                MarketLabel.SetBounds(10, 100, 230, 20);

                //Placed here to prevent errors
                Label QtyLabel = new();
                QtyLabel.Text = "Qty (lot):";
                QtyLabel.SetBounds(10, 190, 230, 20);

                System.Windows.Forms.ComboBox Market = new();
                Market.DropDownStyle = ComboBoxStyle.DropDownList;
                string[] Markets = { "Reguler", "Tunai", "Negosiasi" };
                Market.SelectedIndexChanged += Market_SelectedIndexChangedEdit!;
                Market.DataSource = Markets;
                Market.SetBounds(250, 100, 230, 20);
                //Placed here to be able to reference QtyLabel
                void Market_SelectedIndexChangedEdit(object sender, EventArgs e)
                {
                    System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                    int i = ComboBox.SelectedIndex;
                    UpdateQty(i);
                }

                void UpdateQty(int i) { QtyLabel.Text = (i == 2) ? "Qty (Share)" : "Qty (Lot)"; }

                Label ShareNameLabel = new();
                ShareNameLabel.Text = "Share Name:";
                ShareNameLabel.SetBounds(10, 130, 230, 20);

                System.Windows.Forms.TextBox ShareName = new();
                ShareName.Text = TradeList[row].ShareName;
                ShareName.GotFocus += Text_SelectAll;
                ShareName.SetBounds(250, 130, 230, 20);

                Label PriceLabel = new();
                PriceLabel.Text = "Price:";
                PriceLabel.SetBounds(10, 160, 230, 20);

                System.Windows.Forms.TextBox Price = new();
                Price.TextChanged += UpdateLocaleString;
                Price.Text = Convert.ToString(TradeList[row].Price);
                Price.GotFocus += Text_SelectAll;
                Price.SetBounds(250, 160, 230, 20);

                //See location before ComboBox Market

                System.Windows.Forms.TextBox Qty = new();
                Qty.TextChanged += UpdateLocaleString;
                Qty.Text = Convert.ToString(TradeList[row].Qty);
                Qty.GotFocus += Text_SelectAll;
                Qty.SetBounds(250, 190, 230, 20);

                System.Windows.Forms.Button edit = new();
                inputBox.AcceptButton = edit;
                edit.Text = "OK";
                edit.DialogResult = DialogResult.OK;
                edit.BackColor = Color.White;
                edit.ForeColor = Color.Black;
                edit.SetBounds(100, 225, 105, 40);

                System.Windows.Forms.Button delete = new();
                delete.Text = "DELETE";
                delete.DialogResult = DialogResult.No;
                delete.BackColor = Color.White;
                delete.ForeColor = Color.Black;
                delete.SetBounds(305, 225, 105, 40);

                inputBox.Controls.Add(CodeLabel);
                inputBox.Controls.Add(CustomerCode);
                inputBox.Controls.Add(NameLabel);
                inputBox.Controls.Add(CustomerName);
                inputBox.Controls.Add(BrokerageLabel);
                inputBox.Controls.Add(Brokerage);
                inputBox.Controls.Add(MarketLabel);
                inputBox.Controls.Add(Market);
                inputBox.Controls.Add(ShareNameLabel);
                inputBox.Controls.Add(ShareName);
                inputBox.Controls.Add(PriceLabel);
                inputBox.Controls.Add(Price);
                inputBox.Controls.Add(QtyLabel);
                inputBox.Controls.Add(Qty);
                inputBox.Controls.Add(edit);
                inputBox.Controls.Add(delete);

                inputBox.Shown += inputBox_Shown;
                void inputBox_Shown(object? sender, EventArgs e)
                {
                    ComboBox_DataSourceChanged(CustomerCode, CustomerCodeList.FindIndex(a => a.Contains(TradeList[row].CustomerCode)));
                    ComboBox_DataSourceChanged(Brokerage, BrokerageCodeList.FindIndex(a => a.Contains(TradeList[row].Brokerage)));
                    ComboBox_DataSourceChanged(Market, Array.IndexOf(Markets, TradeList[row].Market));
                }

                CustomerCode.SelectedIndexChanged += CustomerCode_SelectedIndexChangedEdit!;
                //Placed here to be able to reference CustomerCode
                void CustomerCode_SelectedIndexChangedEdit(object sender, EventArgs e)
                {
                    System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                    UpdateCustomerName(ComboBox.SelectedIndex, CustomerName, CustomerInfoList);
                }

                DialogResult result = inputBox.ShowDialog();

                if (result == DialogResult.No)
                {
                    TradeList.RemoveAt(row);
                    for (int i = row; i < TradeList.Count; i++)
                    {
                        TradeList[i].No -= 1;
                    }
                    WriteAsJson(Paths.TradeData, TradeList);
                    RefreshDataGridView();
                    return;
                }

                else if (result == DialogResult.OK)
                {
                    string sCode = Convert.ToString(CustomerCode.SelectedItem)!;
                    string sName = CustomerName.Text;
                    string sBrokerage = Convert.ToString(Brokerage.SelectedItem)!;
                    string sMarket = Convert.ToString(Market.SelectedItem)!;
                    string sShareName = ShareName.Text;
                    long sPrice = 0;
                    long sQty = 0;
                    try
                    {
                        sPrice = (Price.Text == "") ? 0 : Convert.ToInt64(Price.Text.Replace(",", ""));
                        sQty = (Qty.Text == "") ? 0 : Convert.ToInt64(Qty.Text.Replace(",", ""));
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("An error occurred: " + ex.Message, "Error");
                    }
                    decimal _fee = (TradeList[row].BS) ? CustomerInfoList[CustomerCode.SelectedIndex].SellFee : CustomerInfoList[CustomerCode.SelectedIndex].BuyFee;
                    TradeList[row] = new TradeData(row + 1, TradeList[row].BS, sCode, sName, sBrokerage, sMarket, sShareName, sPrice, sQty, _fee);
                    WriteAsJson(Paths.TradeData, TradeList);
                    RefreshDataGridView();
                    return;
                }
            }
        }

        static private void ComboBox_DataSourceChanged(object sender, int i)
        {
            try
            {
                System.Windows.Forms.ComboBox comboBox = (System.Windows.Forms.ComboBox)sender;
                comboBox.SelectedIndex = i;
            }
            catch (Exception ex) { MessageBox.Show("Combo Box not found"); }
        }

        // Method for creating buy and sell forms

        private void InputBox(string prompt, string title, bool BS, bool reopened = false, int _CustomerCode = 0, int _Brokerage = 0, int _Market = 0, string _Share = "")
        {
            List<TradeData> tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);

            Form inputBox = new()
            {
                Text = title,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 325,
                BackColor = (!BS) ? Color.DarkRed : Color.ForestGreen,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.White,
                MaximizeBox = false
            };

            inputBox.KeyPreview = true;
            inputBox.KeyDown += BSForm_KeyDown;

            void BSForm_KeyDown(object? sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape)
                {
                    inputBox.Close();
                }
            }

            Label CodeLabel = new();
            CodeLabel.Text = "Customer Code:";
            CodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox CustomerCode = new();
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.SetBounds(250, 10, 230, 20);

            Label NameLabel = new();
            NameLabel.Text = "Customer Name:";
            NameLabel.SetBounds(10, 40, 230, 20);

            /*System.Windows.Forms.TextBox CustomerName = new();
            CustomerName.SetBounds(250, 40, 230, 20);*/

            Label CustomerName = new();
            CustomerName.BackColor = Color.White;
            CustomerName.ForeColor = Color.Black;
            CustomerName.SetBounds(250, 40, 230, 20);

            Label BrokerageLabel = new();
            BrokerageLabel.Text = "Brokerage:";
            BrokerageLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.ComboBox Brokerage = new();
            Brokerage.DropDownStyle = ComboBoxStyle.DropDownList;
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageCodeList = new();
            try
            {
                for (int i = 0; i < BrokerageInfoList.Count; i++) { BrokerageCodeList.Add(BrokerageInfoList[i].BrokerageCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Brokerage Found");
            }
            Brokerage.DataSource = BrokerageCodeList;
            Brokerage.SetBounds(250, 70, 230, 20);

            Label MarketLabel = new();
            MarketLabel.Text = "Market:";
            MarketLabel.SetBounds(10, 100, 230, 20);

            //Placed here to prevent errors
            Label QtyLabel = new();
            QtyLabel.Text = "Qty (lot):";
            QtyLabel.SetBounds(10, 190, 230, 20);

            System.Windows.Forms.ComboBox Market = new();
            Market.DropDownStyle = ComboBoxStyle.DropDownList;
            string[] Markets = { "Reguler", "Tunai", "Negosiasi" };
            Market.DataSource = Markets;
            Market.SetBounds(250, 100, 230, 20);
            Market.SelectedIndexChanged += Market_SelectedIndexChangedEdit!;
            CustomerName.SetBounds(250, 40, 230, 20);
            //Placed here to be able to reference QtyLabel
            void Market_SelectedIndexChangedEdit(object sender, EventArgs e)
            {
                System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                int i = ComboBox.SelectedIndex;
                QtyLabel.Text = (i == 2) ? "Qty (Share)" : "Qty (Lot)";
            }

            Label ShareNameLabel = new();
            ShareNameLabel.Text = "Share Name:";
            ShareNameLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox ShareName = new();
            ShareName.GotFocus += Text_SelectAll;
            ShareName.SetBounds(250, 130, 230, 20);

            Label PriceLabel = new();
            PriceLabel.Text = "Price:";
            PriceLabel.SetBounds(10, 160, 230, 20);

            System.Windows.Forms.TextBox Price = new();
            Price.TextChanged += UpdateLocaleString;
            Price.GotFocus += Text_SelectAll;
            Price.SetBounds(250, 160, 230, 20);

            //See location before ComboBox Market

            System.Windows.Forms.TextBox Qty = new();
            Qty.TextChanged += UpdateLocaleString;
            Qty.GotFocus += Text_SelectAll;
            Qty.SetBounds(250, 190, 230, 20);

            System.Windows.Forms.Button button = new();
            button.Text = "OK";
            inputBox.AcceptButton = button;
            button.DialogResult = DialogResult.OK;
            button.BackColor = Color.White;
            button.ForeColor = Color.Black;
            button.SetBounds(200, 225, 110, 40);

            inputBox.Controls.Add(CodeLabel);
            inputBox.Controls.Add(CustomerCode);
            inputBox.Controls.Add(NameLabel);
            inputBox.Controls.Add(CustomerName);
            inputBox.Controls.Add(BrokerageLabel);
            inputBox.Controls.Add(Brokerage);
            inputBox.Controls.Add(MarketLabel);
            inputBox.Controls.Add(Market);
            inputBox.Controls.Add(ShareNameLabel);
            inputBox.Controls.Add(ShareName);
            inputBox.Controls.Add(PriceLabel);
            inputBox.Controls.Add(Price);
            inputBox.Controls.Add(QtyLabel);
            inputBox.Controls.Add(Qty);
            inputBox.Controls.Add(button);

            UpdateCustomerName(0, CustomerName, CustomerInfoList);
            CustomerCode.SelectedIndexChanged += CustomerCode_SelectedIndexChangedEdit!;
            //Placed here to be able to reference CustomerCode
            void CustomerCode_SelectedIndexChangedEdit(object sender, EventArgs e)
            {
                System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                UpdateCustomerName(ComboBox.SelectedIndex, CustomerName, CustomerInfoList);
            }

            inputBox.AcceptButton = button;

            inputBox.Shown += inputBox_Shown;


            void inputBox_Shown(object? sender, EventArgs e)
            {
                if (reopened)
                {
                    CustomerCode.SelectedIndex = _CustomerCode;
                    Brokerage.SelectedIndex = _Brokerage;
                    Market.SelectedIndex = _Market;
                    ShareName.Text = _Share;
                    Price.Focus();
                }
            }

            DialogResult result = inputBox.ShowDialog();

            if (result == DialogResult.OK)
            {
                string stringBS = (BS) ? "Sell" : "Buy";
                string sCode = Convert.ToString(CustomerCode.SelectedItem)!;
                string sName = CustomerName.Text;
                string sBrokerage = Convert.ToString(Brokerage.SelectedItem)!;
                string sMarket = Convert.ToString(Market.SelectedItem)!;
                string sShareName = ShareName.Text;
                long sPrice = 0;
                long sQty = 0;
                try
                {
                    sPrice = (Price.Text == "") ? 0 : Convert.ToInt64(Price.Text.Replace(",", ""));
                    sQty = (Qty.Text == "") ? 0 : Convert.ToInt64(Qty.Text.Replace(",", ""));
                    bool aa = Price.Text == "";
                }
                catch (Exception ex)
                {
                    MessageBox.Show("An error occurred: " + ex.Message, "Input Box Error");
                }

                decimal _fee = (BS) ? CustomerInfoList[CustomerCode.SelectedIndex].SellFee : CustomerInfoList[CustomerCode.SelectedIndex].BuyFee;
                tradeList.Add(new TradeData(tradeList.Count + 1, BS, sCode, sName, sBrokerage, sMarket, sShareName, sPrice, sQty, _fee));
                WriteAsJson(Paths.TradeData, tradeList);

                RefreshDataGridView();
                if (ConvertJsonToObject<Settings>(Paths.Settings).AutoReopenForms) { InputBox(prompt, title, BS, true, CustomerCode.SelectedIndex, Brokerage.SelectedIndex, Market.SelectedIndex, sShareName); }
            }
        }

        //Small methods; most handle events relating to the forms

        static private void UpdateCustomerName(int i, Label CustomerName, List<CustomerInfo> CustomerInfoList)
        {
            try { CustomerName.Text = CustomerInfoList[i].CustomerName; }
            catch { return; }
        }

        private void Text_SelectAll(object? sender, EventArgs e)
        {
            if (sender == null) { return; }
            System.Windows.Forms.TextBox textbox = (System.Windows.Forms.TextBox)sender;
            textbox.SelectAll();
        }

        private void UpdateLocaleString(object? sender, EventArgs e)
        {
            if (sender == null) { return; }
            System.Windows.Forms.TextBox textBox = (System.Windows.Forms.TextBox)sender;
            int cursorPosition = textBox.SelectionStart;
            try
            {
                long number;
                if (textBox == null || textBox.Text == "" || textBox.Text == "-") { return; }
                number = Convert.ToInt64(textBox.Text.Replace(",", ""));
                int countInit = textBox.Text.Split(new[] { ',' }, StringSplitOptions.None).Length;

                string formattedNumber = number.ToString("#,##0", CultureInfo.GetCultureInfo("en-US"));
                textBox.Text = formattedNumber;
                int countFinal = formattedNumber.Split(new[] { ',' }, StringSplitOptions.None).Length;
                //Shifts the selection to the right if comma is added, and left if comma is removed
                textBox.SelectionStart = (cursorPosition > 0) ? cursorPosition + countFinal - countInit : cursorPosition;
            }
            catch (Exception) { MessageBox.Show("Only accepts numbers as inputs"); textBox.SelectionLength = 0; textBox.SelectionStart = cursorPosition; SendKeys.Send("{BS}"); }
        }

        private void RefreshDataGridView()
        {
            List<TradeData> tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            dataGridView1.DataSource = tradeList;
        }

        static public void CloseWhenEscaped(object? sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape)
            {
                if (sender == null) { return; }
                Form form = (Form)sender;
                form.Close();
            }
        }

        static private dynamic SortList<T>(List<T> OrderedList, string attribute, bool ascending = true)
        {
            PropertyInfo propertyInfo = typeof(T).GetProperty(attribute)!;
            if (propertyInfo == null) { MessageBox.Show($"Invalid sortByAttribute: {attribute}"); return OrderedList; }
            OrderedList = (ascending) ? OrderedList.OrderBy(s => propertyInfo.GetValue(s)).ToList() : OrderedList.OrderByDescending(s => propertyInfo.GetValue(s)).ToList();
            return OrderedList;
        }

        static private CompanyData AddCompanyBank(CompanyData companyData)
        {
            if(companyData.BankDetails.Count >= 2)
            {
                MessageBox.Show("Cannot add new bank: maximum limit reached!");
                return companyData;
            }
            Form inputBox = new()
            {
                Text = "Add New Bank",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 205,
                MaximizeBox = false
            };

            Label BankAccountLabel = new();
            BankAccountLabel.Text = "Bank Account: ";
            BankAccountLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.TextBox BankAccount = new();
            BankAccount.SetBounds(250, 10, 230, 20);

            Label BankNumberLabel = new();
            BankNumberLabel.Text = "Bank Number: ";
            BankNumberLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox BankNumber = new();
            BankNumber.SetBounds(250, 40, 230, 20);

            Label BankNameLabel = new();
            BankNameLabel.Text = "Account Name: ";
            BankNameLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox BankName = new();
            BankName.SetBounds(250, 70, 230, 20);

            System.Windows.Forms.Button Add = new();
            Add.Text = "Add";
            inputBox.AcceptButton = Add;
            Add.DialogResult = DialogResult.OK;
            Add.SetBounds(200, 105, 110, 40);

            inputBox.Controls.Add(BankAccountLabel);
            inputBox.Controls.Add(BankAccount);
            inputBox.Controls.Add(BankNumberLabel);
            inputBox.Controls.Add(BankNumber);
            inputBox.Controls.Add(BankNameLabel);
            inputBox.Controls.Add(BankName);
            inputBox.Controls.Add(Add);

            if (inputBox.ShowDialog() == DialogResult.OK)
            {
                companyData.BankDetails.Add(new CompanyData.BankDetail()
                {
                    BankAccount = BankAccount.Text,
                    BankNumber = BankNumber.Text,
                    BankName = BankName.Text
                });
                encryptCompanyData(companyData);
                return companyData;
            }
            else
            {
                return companyData;
            }
        }

        static private void EditBankDetails(object sender, DataGridViewCellEventArgs e, CompanyData companyData)
        {
            int row = e.RowIndex;
            if (row < 0) { return; }
            DataGridView dgv = (DataGridView)sender;
            CompanyData.BankDetail initBankDetail;

            try
            {
                initBankDetail = companyData.BankDetails[row];
            }
            catch
            {
                return;
            }

            Form inputBox = new()
            {
                Text = "Edit Bank",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 205,
                MaximizeBox = false
            };

            Label BankAccountLabel = new();
            BankAccountLabel.Text = "Bank Account: ";
            BankAccountLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.TextBox BankAccount = new();
            BankAccount.Text = initBankDetail.BankAccount;
            BankAccount.SetBounds(250, 10, 230, 20);

            Label BankNumberLabel = new();
            BankNumberLabel.Text = "Bank Number: ";
            BankNumberLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox BankNumber = new();
            BankNumber.Text = initBankDetail.BankNumber;
            BankNumber.SetBounds(250, 40, 230, 20);

            Label BankNameLabel = new();
            BankNameLabel.Text = "Account Name: ";
            BankNameLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox BankName = new();
            BankName.Text = initBankDetail.BankName;
            BankName.SetBounds(250, 70, 230, 20);

            System.Windows.Forms.Button Ok = new();
            Ok.Text = "Ok";
            inputBox.AcceptButton = Ok;
            Ok.DialogResult = DialogResult.OK;
            Ok.SetBounds(60, 105, 90, 40);

            System.Windows.Forms.Button Delete = new();
            Delete.Text = "Delete";
            Delete.DialogResult = DialogResult.No;
            Delete.SetBounds(210, 105, 90, 40);

            System.Windows.Forms.Button ToAll = new();
            ToAll.Text = "To All";
            ToAll.SetBounds(360, 105, 90, 40);

            inputBox.Controls.Add(BankAccountLabel);
            inputBox.Controls.Add(BankAccount);
            inputBox.Controls.Add(BankNumberLabel);
            inputBox.Controls.Add(BankNumber);
            inputBox.Controls.Add(BankNameLabel);
            inputBox.Controls.Add(BankName);
            inputBox.Controls.Add(Ok);
            inputBox.Controls.Add(Delete);
            inputBox.Controls.Add(ToAll);

            ToAll.Click += (s, e) =>
            {
                CompanyData.BankDetail newBankDetail = new CompanyData.BankDetail()
                {
                    BankAccount = BankAccount.Text,
                    BankNumber = BankNumber.Text,
                    BankName = BankName.Text
                };
                ApplyToAllForm(newBankDetail);
            };

            DialogResult result = inputBox.ShowDialog();
            if (result == DialogResult.OK)
            {
                CompanyData.BankDetail newBankDetail = new CompanyData.BankDetail()
                {
                    BankAccount = BankAccount.Text,
                    BankNumber = BankNumber.Text,
                    BankName = BankName.Text
                };
                companyData.BankDetails[row] = newBankDetail;
                encryptCompanyData(companyData);
                dgv.DataSource = null;
                dgv.DataSource = companyData.BankDetails;
                ChangeDatabaseBanks(initBankDetail, newBankDetail);
                return;
            }
            else if (result == DialogResult.No)
            {
                companyData.BankDetails.RemoveAt(row);
                encryptCompanyData(companyData);
                dgv.DataSource = null;
                dgv.DataSource = companyData.BankDetails;
                if (companyData.BankDetails.Count < 1) { return; }
                ChangeDatabaseBanks(initBankDetail, companyData.BankDetails[0]);
                return;
            }
        }

        private static void ChangeDatabaseBanks(CompanyData.BankDetail initBankDetail, CompanyData.BankDetail newBankDetail)
        {
            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);

            int[] CustomerIndeces = Enumerable.Range(0, CustomerList.Count).Where(i => CustomerList[i].BankDetail.BankNumber == initBankDetail.BankNumber && CustomerList[i].BankDetail.BankAccount == initBankDetail.BankAccount).ToArray();
            int[] BrokerageIndeces = Enumerable.Range(0, BrokerageList.Count).Where(i => BrokerageList[i].BankDetail.BankNumber == initBankDetail.BankNumber && BrokerageList[i].BankDetail.BankAccount == initBankDetail.BankAccount).ToArray();

            for (int i = 0; i < CustomerIndeces.Length; i++)
            {
                CustomerList[CustomerIndeces[i]].BankDetail = newBankDetail!;
            }
            for (int i = 0; i < BrokerageIndeces.Length; i++)
            {
                BrokerageList[BrokerageIndeces[i]].BankDetail = newBankDetail!;
            }

            WriteAsJson(Paths.CustomerData, CustomerList);
            WriteAsJson(Paths.BrokerageData, BrokerageList);
        }

        private static void ApplyToAllForm(CompanyData.BankDetail newBankDetail)
        {
            Form inputBox = new()
            {
                Text = "Edit Bank",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 540,
                Height = 145,
                MaximizeBox = false
            };

            Label Text = new();
            Text.Text = "Are you sure you want to set all database bank to this?";
            Text.SetBounds(10, 10, 500, 20);

            System.Windows.Forms.Button Yes = new();
            Yes.Text = "Yes";
            Yes.DialogResult = DialogResult.OK;
            Yes.SetBounds(30, 45, 120, 40);

            System.Windows.Forms.Button Customer = new();
            Customer.Text = "Customer";
            Customer.DialogResult = DialogResult.Continue;
            Customer.SetBounds(150, 45, 120, 40);

            System.Windows.Forms.Button Brokerage = new();
            Brokerage.Text = "Brokerage";
            Brokerage.DialogResult = DialogResult.TryAgain;
            Brokerage.SetBounds(270, 45, 120, 40);

            System.Windows.Forms.Button Cancel = new();
            Cancel.Text = "Cancel";
            Cancel.DialogResult = DialogResult.Cancel;
            Cancel.SetBounds(390, 45, 120, 40);

            inputBox.Controls.Add(Text);
            inputBox.Controls.Add(Yes);
            inputBox.Controls.Add(Customer);
            inputBox.Controls.Add(Brokerage);
            inputBox.Controls.Add(Cancel);

            DialogResult result = inputBox.ShowDialog();

            if (result == DialogResult.OK || result == DialogResult.Continue)
            {
                List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                for (int i = 0; i < CustomerList.Count; i++)
                {
                    CustomerList[i].BankDetail = newBankDetail;
                }
                WriteAsJson(Paths.CustomerData, CustomerList);
            }
            if (result == DialogResult.OK || result == DialogResult.TryAgain)
            {
                List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
                for (int i = 0; i < BrokerageList.Count; i++)
                {
                    BrokerageList[i].BankDetail = newBankDetail;
                }
                WriteAsJson(Paths.BrokerageData, BrokerageList);
            }
            return;
        }

        static private List<TradeData> ReindexList(List<TradeData> OrderedList)
        {
            for (int i = 0; i < OrderedList.Count; i++) { OrderedList[i].No = i + 1; }
            return OrderedList;
        }

        static private List<TradeData> ReconcileList(List<TradeData> tradeData)
        {
            List<TradeData> ReconciledList = new();
            long qty = 0;
            if (tradeData.Count == 0) { MessageBox.Show("Reconcile Error: Data Not Found!"); return ReconciledList; }
            for (int i = 1; i <= tradeData.Count; i++)
            {
                if (i == tradeData.Count && qty != 0) { TradeData _tradeData = tradeData[i - 1]; _tradeData.Qty += qty; qty = 0; ReconciledList.Add(_tradeData); return ReconciledList; }
                else if (i == tradeData.Count) { ReconciledList.Add(tradeData[i - 1]); return ReconciledList; }
                if (tradeData[i].ShareName == tradeData[i - 1].ShareName && tradeData[i].Price == tradeData[i - 1].Price && tradeData[i].BSString == tradeData[i - 1].BSString && tradeData[i].Market == tradeData[i - 1].Market) { qty += tradeData[i - 1].Qty; }
                else { TradeData _tradeData = tradeData[i - 1]; _tradeData.Qty += qty; qty = 0; ReconciledList.Add(_tradeData); }
            }
            MessageBox.Show("Reconcile Error: Unknown Error!");
            return ReconciledList;
        }

        static private dynamic SelectFile(string _InitialDirectory, string _Filter, bool multiselect = false)
        {
            var dlg = new OpenFileDialog()
            {
                InitialDirectory = Path.GetFullPath(_InitialDirectory),
                Filter = _Filter,
                RestoreDirectory = true,
                Multiselect = multiselect
            };
            if (multiselect)
            {
                if (dlg.ShowDialog() != DialogResult.OK) { return new string[] { "" }; }
                return dlg.FileNames;
            }
            if (dlg.ShowDialog() != DialogResult.OK) { return ""; }
            return dlg.FileName;
        }

        static private DateTime[]? AskForDate(string title)
        {
            Form form = new Form()
            {
                Text = title,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 180,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Transaction Date";
            TransactionDateLabel.SetBounds(10, 10, 220, 20);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Today;
            TransactionDate.SetBounds(230, 10, 250, 20);

            Label DueDateLabel = new();
            DueDateLabel.Text = "Due Date";
            DueDateLabel.SetBounds(10, 40, 220, 20);

            DateTimePicker DueDate = new();
            DueDate.Value = DateTime.Today.AddDays(2);
            if (DueDate.Value.DayOfWeek == DayOfWeek.Saturday || DueDate.Value.DayOfWeek == DayOfWeek.Sunday) { DueDate.Value = DueDate.Value.AddDays(2); }
            DueDate.SetBounds(230, 40, 250, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Compile";
            Compile.DialogResult = DialogResult.OK;
            form.AcceptButton = Compile;
            Compile.SetBounds(200, 80, 110, 40);

            form.Controls.Add(TransactionDateLabel);
            form.Controls.Add(TransactionDate);
            form.Controls.Add(DueDateLabel);
            form.Controls.Add(DueDate);
            form.Controls.Add(Compile);

            form.KeyDown += CloseWhenEscaped;

            if (form.ShowDialog() == DialogResult.OK)
            {
                DateTime[] Dates = { TransactionDate.Value, DueDate.Value };
                return Dates;
            }
            else { return null; }
        }

        static private bool IsCustomer(string Identifier)
        {
            List<CustomerInfo> customerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            for (int i = 0; i < customerList.Count; i++)
            {
                if (Identifier == customerList[i].CustomerCode) { return true; }
            }
            return false;
        }

        private bool SaveAndOpenPDF(string path, string filename, PdfDocument document)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            Directory.CreateDirectory(path);
            if (filename[0] == '\\') { filename = filename.Remove(0, 1); }
            if (!settings.AutoSavePDF)
            {
                try
                {
                    var dlg = new SaveFileDialog()
                    {
                        Filter = "PDF File|*.pdf",
                        Title = "Save PDF",
                        InitialDirectory = Path.GetFullPath(path),
                        FileName = filename
                    };

                    if (dlg.ShowDialog() == DialogResult.OK && dlg.FileName != "")
                    {
                        filename = Path.GetFullPath(dlg.FileName);
                        document.Save(filename);
                    }

                    else { return false; }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: Unable to save file\nPlease check the PDF Path in the settings menu and try again\n" + ex); return false;

                }
                //Load PDF File for viewing
                Process.Start(new ProcessStartInfo(filename) { UseShellExecute = true });
                return true;
            }
            else
            {
                try
                {
                    document.Save($"{path}\\{filename}.pdf");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: Unable to save file\nPlease check the PDF Path in the settings menu and try again\n" + ex); return false;
                }
                //Load PDF File for viewing
                Process.Start(new ProcessStartInfo($"{path}\\{filename}.pdf") { UseShellExecute = true });
                return true;
            }
        }

        private void DrawSpecimen(PdfDocument document, XGraphics gfx)
        {
            XForm form = new XForm(document, 600, 150);
            XGraphics formGfx = XGraphics.FromForm(form);
            /*formGfx.DrawString("[Sample]", new XFont("Verdana", 120, XFontStyle.Bold), new XSolidBrush(XColor.FromArgb(230, 230, 230)), 300, 75, XStringFormats.Center);
            formGfx.Dispose();
            gfx.RotateAtTransform(60, new XPoint(300, 75));
            gfx.DrawImage(form, 280, 150);
            gfx.RotateAtTransform(-60, new XPoint(300, 75));*/
            XForm serialForm = new XForm(document, 600, 150);
            formGfx = XGraphics.FromForm(serialForm);
            formGfx.DrawString("CA032409S", new XFont("Verdana", 5, XFontStyle.Bold), new XSolidBrush(XColor.FromArgb(230, 230, 230)), 25, 10, XStringFormats.TopLeft); formGfx.Dispose();
            gfx.DrawImage(serialForm, 0, 0);
        }

        private static long addMaterai(long gross, long net, string BrokerageCode)
        {
            if (gross > 10000000 && BrokerageCode.Length < 5)
            {
                return net -= 10000;
            }
            return net;
        }

        private static void SetCombobox(ComboBox[] cb)
        {
            for (int i = 0; i < cb.Length; i++)
            {
                cb[i].SelectedIndex = 0;
            }
        }

        //Custom methods to save and read JSON files

        public static void WriteAsJson(string path, object data)
        {
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            Directory.CreateDirectory(path.Remove(index));
            File.WriteAllText(path, JsonConvert.SerializeObject(data));
        }

        public static dynamic ConvertJsonToObject<T>(string path) where T : new()
        {
            T _object = new();
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            try { string text = File.ReadAllText(path); if (text == "") { return _object; } _object = JsonConvert.DeserializeObject<T>(text)!; }
            catch (FileNotFoundException) { Directory.CreateDirectory(path.Remove(index)); File.WriteAllText(path, JsonConvert.SerializeObject(_object)); }
            catch (Exception ex) { MessageBox.Show($"Error converting {path}:" + ex, "Converting Json Failed"); Debug.WriteLine(ex); }
            return _object;
        }

        //Method for reading data in an excel worksheet and converting it to trade data

        void AddExcelData(ExcelWorksheet worksheet, bool BuyOrSell)
        {
            string CustomerCode = worksheet.Cells[3, 3].GetValue<string>();
            List<CustomerInfo> customerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            CustomerInfo? customerInfo = customerList.FirstOrDefault(c => c.CustomerCode == CustomerCode);
            if (customerInfo == null) { MessageBox.Show($"No matching customer data found: {CustomerCode}"); return; }
            string CustomerName = customerInfo.CustomerName!;
            decimal fee = (BuyOrSell) ? customerInfo.BuyFee : customerInfo.SellFee;
            string Share = worksheet.Cells[4, 3].GetValue<string>();
            string Market = worksheet.Cells[6, 3].GetValue<string>();
            int i = 0;
            int brokerAmount = 0;
            for (int k = 0; k < 100; k++) //find the number of brokers
            {
                if (worksheet.Cells[8, 3 + k].GetValue<string>() == null || worksheet.Cells[7, 3 + k].GetValue<string>() == "0") { break; }
                brokerAmount++;
            }
            List<TradeData> TradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            for (int j = 9; j < 100; j++)
            {
                if (i > 2) { break; }
                if (worksheet.Cells[j, 2].GetValue<int>() == 0) { i++; continue; }
                for (int l = 0; l < brokerAmount; l++)
                {
                    if (worksheet.Cells[j, 3 + l].GetValue<int>() == 0) { continue; }
                    try
                    {
                        TradeData tradeData = new(TradeList.Count + 1, !BuyOrSell, CustomerCode, CustomerName,
                        worksheet.Cells[8, 3 + l].GetValue<string>(), Market, Share, worksheet.Cells[j, 2].GetValue<int>(),
                        worksheet.Cells[j, 3 + l].GetValue<int>(), fee);
                        TradeList.Add(tradeData);
                    }
                    catch (Exception ex) { MessageBox.Show(ex.Message); }
                }
            }

            WriteAsJson(Paths.TradeData, TradeList);
            RefreshDataGridView();
        }

        //This method reduces lag experienced when rendering data grid view

        static private void SetDoubleBuffer(Control dgv, bool DoubleBuffered)
        {
            typeof(Control).InvokeMember("DoubleBuffered",
                BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.SetProperty,
                null, dgv, new object[] { DoubleBuffered });
        }

        //Methods for daily net quantity and net value compile

        private void DailyReportStockCompile(bool OpenArchive = false)
        {
            DateTime[]? Dates = AskForDate("Create Daily Report (Stock)");
            if (Dates == null) { return; }

            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1 || OpenArchive)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            List<string> OtherCode = new();

            //Add Customer
            tradeData = tradeData.OrderBy(a => a.CustomerCode).ThenBy(a => a.Brokerage).ThenBy(a => a.ShareName).ToList();
            string CustomerCode = tradeData[0].CustomerCode;
            string BrokerageCode = tradeData[0].Brokerage;
            string ShareName = tradeData[0].ShareName;
            short isBuy = Convert.ToInt16(!tradeData[0].BS);
            short isSell = Convert.ToInt16(tradeData[0].BS);
            long QtyBuy = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * isBuy : tradeData[0].Qty * isBuy * 100;
            long QtySell = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * isSell : tradeData[0].Qty * isSell * 100;

            for (int i = 1; i < tradeData.Count; i++)
            {
                int isNego = tradeData[i].Market == "Negosiasi" ? 1 : 100;
                if (tradeData[i].CustomerCode != CustomerCode || tradeData[i].Brokerage != BrokerageCode || tradeData[i].ShareName != ShareName)
                {
                    compiledItemList.Add(new DailyReport()
                    {
                        CustomerCode = CustomerCode,
                        BrokerageCode = BrokerageCode,
                        ShareName = ShareName,
                        QtyBuy = QtyBuy,
                        QtySell = QtySell
                    });
                    CustomerCode = tradeData[i].CustomerCode;
                    BrokerageCode = tradeData[i].Brokerage;
                    ShareName = tradeData[i].ShareName;
                    isBuy = Convert.ToInt16(!tradeData[i].BS);
                    isSell = Convert.ToInt16(tradeData[i].BS);
                    QtyBuy = tradeData[i].Qty * isBuy * isNego;
                    QtySell = tradeData[i].Qty * isSell * isNego;
                    continue;
                }
                isBuy = Convert.ToInt16(!tradeData[i].BS);
                isSell = Convert.ToInt16(tradeData[i].BS);
                QtyBuy += tradeData[i].Qty * isBuy * isNego;
                QtySell += tradeData[i].Qty * isSell * isNego;
            }
            compiledItemList.Add(new DailyReport()
            {
                CustomerCode = CustomerCode,
                BrokerageCode = BrokerageCode,
                ShareName = ShareName,
                QtyBuy = QtyBuy,
                QtySell = QtySell
            });

            bool success = DailyReportStockPDF(compiledItemList, Dates[0], Dates[1]);
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            if (success && settings.AutoUpdateStock) { SavePersonelTracker(compiledItemList, OtherCode); }
        }

        private void DailyReportCashflowCompile(bool OpenArchive = false)
        {
            DateTime[]? Dates = AskForDate($"Create Daily Report (Cashflow)");
            if (Dates == null) { return; }

            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1 || OpenArchive)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            List<string> OtherCode = new();

            //Add Customer
            tradeData = tradeData.OrderBy(a => a.CustomerCode).ThenBy(a => a.Brokerage).ThenBy(a => a.ShareName).ToList();
            string CustomerCode = tradeData[0].CustomerCode;
            string BrokerageCode = tradeData[0].Brokerage;
            short isBuy = Convert.ToInt16(!tradeData[0].BS);
            short isSell = Convert.ToInt16(tradeData[0].BS);
            long GrossBuy = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * tradeData[0].Price * isBuy : tradeData[0].Qty * tradeData[0].Price * isBuy * 100;
            long GrossSell = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * tradeData[0].Price * isSell : tradeData[0].Qty * tradeData[0].Price * isSell * 100;
            decimal BuyFeeC = 1 + FindFee<CustomerInfo>(CustomerCode, true);
            decimal SellFeeC = 1 - FindFee<CustomerInfo>(CustomerCode, false);
            decimal BuyFeeB = 1 + FindFee<BrokerageInfo>(BrokerageCode, true);
            decimal SellFeeB = 1 - FindFee<BrokerageInfo>(BrokerageCode, false);
            double NetCustomer = tradeData[0].Market == "Negosiasi" ? tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(BuyFeeC * isBuy - SellFeeC * isSell) : tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(BuyFeeC * isBuy - SellFeeC * isSell) * 100;
            double TempBrokerage = tradeData[0].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
            double NetBrokerage = tradeData[0].Market == "Negosiasi" ? TempBrokerage : TempBrokerage * 100;

            for (int i = 1; i < tradeData.Count; i++)
            {
                int isNego = tradeData[i].Market == "Negosiasi" ? 1 : 100;
                if (tradeData[i].CustomerCode != CustomerCode || tradeData[i].Brokerage != BrokerageCode)
                {
                    //Old materai; Adds 10k per brokerage per customer instead of per brokerage
                    /*if (GrossBuy + GrossSell > 10000000 && BrokerageCode.Length < 5)
                    {
                        NetCustomer += CustomerList.Find(a => a.CustomerCode == CustomerCode)!.Materai ? 10000 : 0;
                        NetBrokerage -= 10000;
                    }*/
                    compiledItemList.Add(new DailyReport()
                    {
                        CustomerCode = CustomerCode,
                        BrokerageCode = BrokerageCode,
                        GrossBuy = GrossBuy,
                        GrossSell = GrossSell,
                        NetCustomer = NetCustomer,
                        NetBrokerage = NetBrokerage
                    });
                    CustomerCode = tradeData[i].CustomerCode;
                    BrokerageCode = tradeData[i].Brokerage;
                    isBuy = Convert.ToInt16(!tradeData[i].BS);
                    isSell = Convert.ToInt16(tradeData[i].BS);
                    GrossBuy = tradeData[i].Qty * tradeData[i].Price * isBuy * isNego;
                    GrossSell = tradeData[i].Qty * tradeData[i].Price * isSell * isNego;
                    BuyFeeC = FindFee<CustomerInfo>(CustomerCode, true) + 1;
                    SellFeeC = -FindFee<CustomerInfo>(CustomerCode, false) + 1;
                    BuyFeeB = FindFee<BrokerageInfo>(BrokerageCode, true) + 1;
                    SellFeeB = -FindFee<BrokerageInfo>(BrokerageCode, false) + 1;
                    NetCustomer = Convert.ToDouble(tradeData[i].Price * tradeData[i].Qty * (BuyFeeC * isBuy - SellFeeC * isSell) * isNego);
                    TempBrokerage = tradeData[i].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
                    NetBrokerage = TempBrokerage * isNego;
                    continue;
                }
                isBuy = Convert.ToInt16(!tradeData[i].BS);
                isSell = Convert.ToInt16(tradeData[i].BS);
                GrossBuy += tradeData[i].Qty * tradeData[i].Price * isBuy * isNego;
                GrossSell += tradeData[i].Qty * tradeData[i].Price * isSell * isNego;
                NetCustomer += Convert.ToDouble(tradeData[i].Price * tradeData[i].Qty * (BuyFeeC * isBuy - SellFeeC * isSell) * isNego);
                TempBrokerage = tradeData[i].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
                NetBrokerage += TempBrokerage * isNego;
            }
            //Old materai; Adds 10k per brokerage per customer instead of per brokerage
            /*if (GrossBuy + GrossSell > 10000000 && BrokerageCode.Length < 5)
            {
                NetCustomer += CustomerList.Find(a => a.CustomerCode == CustomerCode)!.Materai ? 10000 : 0;
                NetBrokerage -= 10000;
            }*/
            compiledItemList.Add(new DailyReport()
            {
                CustomerCode = CustomerCode,
                BrokerageCode = BrokerageCode,
                GrossBuy = GrossBuy,
                GrossSell = GrossSell,
                NetCustomer = NetCustomer,
                NetBrokerage = NetBrokerage
            });

            DailyReportCashflowPDF(compiledItemList, Dates[0], Dates[1]);
            SaveDailyReportData(Paths.DailyReportBack, compiledItemList, Dates[0], Dates[1]);
        }

        private List<DailyReport> DailyReportStockCompileNew(bool OpenArchive = false)
        {
            List<DailyReport> emptyList = new();

            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1 || OpenArchive)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return emptyList; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            List<string> OtherCode = new();

            //Add Customer
            tradeData = tradeData.OrderBy(a => a.CustomerCode).ThenBy(a => a.Brokerage).ThenBy(a => a.ShareName).ToList();
            string CustomerCode = tradeData[0].CustomerCode;
            string BrokerageCode = tradeData[0].Brokerage;
            string ShareName = tradeData[0].ShareName;
            short isBuy = Convert.ToInt16(!tradeData[0].BS);
            short isSell = Convert.ToInt16(tradeData[0].BS);
            long QtyBuy = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * isBuy : tradeData[0].Qty * isBuy * 100;
            long QtySell = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * isSell : tradeData[0].Qty * isSell * 100;

            for (int i = 1; i < tradeData.Count; i++)
            {
                int isNego = tradeData[i].Market == "Negosiasi" ? 1 : 100;
                if (tradeData[i].CustomerCode != CustomerCode || tradeData[i].Brokerage != BrokerageCode || tradeData[i].ShareName != ShareName)
                {
                    compiledItemList.Add(new DailyReport()
                    {
                        CustomerCode = CustomerCode,
                        BrokerageCode = BrokerageCode,
                        ShareName = ShareName,
                        QtyBuy = QtyBuy,
                        QtySell = QtySell
                    });
                    CustomerCode = tradeData[i].CustomerCode;
                    BrokerageCode = tradeData[i].Brokerage;
                    ShareName = tradeData[i].ShareName;
                    isBuy = Convert.ToInt16(!tradeData[i].BS);
                    isSell = Convert.ToInt16(tradeData[i].BS);
                    QtyBuy = tradeData[i].Qty * isBuy * isNego;
                    QtySell = tradeData[i].Qty * isSell * isNego;
                    continue;
                }
                isBuy = Convert.ToInt16(!tradeData[i].BS);
                isSell = Convert.ToInt16(tradeData[i].BS);
                QtyBuy += tradeData[i].Qty * isBuy * isNego;
                QtySell += tradeData[i].Qty * isSell * isNego;
            }
            compiledItemList.Add(new DailyReport()
            {
                CustomerCode = CustomerCode,
                BrokerageCode = BrokerageCode,
                ShareName = ShareName,
                QtyBuy = QtyBuy,
                QtySell = QtySell
            });

            return compiledItemList;
        }

        private List<DailyReport> DailyReportCashflowCompileNew(bool OpenArchive = false)
        {
            List<DailyReport> emptyList = new();

            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1 || OpenArchive)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return emptyList; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            List<string> OtherCode = new();

            //Add Customer
            tradeData = tradeData.OrderBy(a => a.CustomerCode).ThenBy(a => a.Brokerage).ThenBy(a => a.ShareName).ToList();
            string CustomerCode = tradeData[0].CustomerCode;
            string BrokerageCode = tradeData[0].Brokerage;
            string ShareName = tradeData[0].ShareName;
            short isBuy = Convert.ToInt16(!tradeData[0].BS);
            short isSell = Convert.ToInt16(tradeData[0].BS);
            long GrossBuy = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * tradeData[0].Price * isBuy : tradeData[0].Qty * tradeData[0].Price * isBuy * 100;
            long GrossSell = tradeData[0].Market == "Negosiasi" ? tradeData[0].Qty * tradeData[0].Price * isSell : tradeData[0].Qty * tradeData[0].Price * isSell * 100;
            decimal BuyFeeC = 1 + FindFee<CustomerInfo>(CustomerCode, true);
            decimal SellFeeC = 1 - FindFee<CustomerInfo>(CustomerCode, false);
            decimal BuyFeeB = 1 + FindFee<BrokerageInfo>(BrokerageCode, true);
            decimal SellFeeB = 1 - FindFee<BrokerageInfo>(BrokerageCode, false);
            double NetCustomer = tradeData[0].Market == "Negosiasi" ? tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(BuyFeeC * isBuy - SellFeeC * isSell) : tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(BuyFeeC * isBuy - SellFeeC * isSell) * 100;
            double TempBrokerage = tradeData[0].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[0].Price * tradeData[0].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
            double NetBrokerage = tradeData[0].Market == "Negosiasi" ? TempBrokerage : TempBrokerage * 100;

            for (int i = 1; i < tradeData.Count; i++)
            {
                int isNego = tradeData[i].Market == "Negosiasi" ? 1 : 100;
                if (tradeData[i].CustomerCode != CustomerCode || tradeData[i].Brokerage != BrokerageCode || tradeData[i].ShareName == ShareName)
                {
                    //Old materai; Adds 10k per brokerage per customer instead of per brokerage
                    /*if (GrossBuy + GrossSell > 10000000 && BrokerageCode.Length < 5)
                    {
                        NetCustomer += CustomerList.Find(a => a.CustomerCode == CustomerCode)!.Materai ? 10000 : 0;
                        NetBrokerage -= 10000;
                    }*/
                    compiledItemList.Add(new DailyReport()
                    {
                        CustomerCode = CustomerCode,
                        BrokerageCode = BrokerageCode,
                        ShareName = ShareName,
                        GrossBuy = GrossBuy,
                        GrossSell = GrossSell,
                        NetCustomer = Math.Round(NetCustomer),
                        NetBrokerage = Math.Round(NetBrokerage)
                    });
                    CustomerCode = tradeData[i].CustomerCode;
                    BrokerageCode = tradeData[i].Brokerage;
                    ShareName = tradeData[i].ShareName;
                    isBuy = Convert.ToInt16(!tradeData[i].BS);
                    isSell = Convert.ToInt16(tradeData[i].BS);
                    GrossBuy = tradeData[i].Qty * tradeData[i].Price * isBuy * isNego;
                    GrossSell = tradeData[i].Qty * tradeData[i].Price * isSell * isNego;
                    BuyFeeC = FindFee<CustomerInfo>(CustomerCode, true) + 1;
                    SellFeeC = -FindFee<CustomerInfo>(CustomerCode, false) + 1;
                    BuyFeeB = FindFee<BrokerageInfo>(BrokerageCode, true) + 1;
                    SellFeeB = -FindFee<BrokerageInfo>(BrokerageCode, false) + 1;
                    NetCustomer = Convert.ToDouble(tradeData[i].Price * tradeData[i].Qty * (BuyFeeC * isBuy - SellFeeC * isSell) * isNego);
                    TempBrokerage = tradeData[i].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
                    NetBrokerage = TempBrokerage * isNego;
                    continue;
                }
                isBuy = Convert.ToInt16(!tradeData[i].BS);
                isSell = Convert.ToInt16(tradeData[i].BS);
                GrossBuy += tradeData[i].Qty * tradeData[i].Price * isBuy * isNego;
                GrossSell += tradeData[i].Qty * tradeData[i].Price * isSell * isNego;
                NetCustomer += Convert.ToDouble(tradeData[i].Price * tradeData[i].Qty * (BuyFeeC * isBuy - SellFeeC * isSell) * isNego);
                TempBrokerage = tradeData[i].ShareName.Length < 6 || BrokerageCode.Length >= 5 ? tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble(SellFeeB * isSell - BuyFeeB * isBuy) : tradeData[i].Price * tradeData[i].Qty * Convert.ToDouble((2 - BuyFeeB) * isSell - BuyFeeB * isBuy);
                NetBrokerage += TempBrokerage * isNego;
            }
            //Old materai; Adds 10k per brokerage per customer instead of per brokerage
            /*if (GrossBuy + GrossSell > 10000000 && BrokerageCode.Length < 5)
            {
                NetCustomer += CustomerList.Find(a => a.CustomerCode == CustomerCode)!.Materai ? 10000 : 0;
                NetBrokerage -= 10000;
            }*/
            compiledItemList.Add(new DailyReport()
            {
                CustomerCode = CustomerCode,
                BrokerageCode = BrokerageCode,
                ShareName = ShareName,
                GrossBuy = GrossBuy,
                GrossSell = GrossSell,
                NetCustomer = Math.Round(NetCustomer),
                NetBrokerage = Math.Round(NetBrokerage)
            });

            return compiledItemList;
        }

        private void DailyReportBalance(bool isCustomer = false)
        {
            string str = isCustomer ? "Customer" : "Brokerage";
            DateTime[]? Dates = AskForDate($"Create Daily Report (Balance " + str + ")");
            if (Dates == null) { return; }
            if (isCustomer) { ShowBalanceCustomerPDF(Dates[0], Dates[1]); return; }
            ShowBalancePDF(Dates[0], Dates[1]);
        }

        private void ShowBalancePDF(DateTime transactionDate, DateTime dueDate)
        {
            Console.WriteLine("Started pdf");
            DailyReportCollection DailyReports = ConvertJsonToObject<DailyReportCollection>($"{Paths.DailyReportBack}/{transactionDate.ToString("dd-MM-yyyy")}.json");
            if (DailyReports == null) { MessageBox.Show("Error: No transactions found \n Please ensure you have chosen the right date"); return; }

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Back End", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Daily Account Balance", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 105, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {transactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 105, 362, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 145, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {dueDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 145, 362, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawHeader();

            List<DailyReport> DailyReportList = DailyReports.DailyReports!;
            List<DailyReport> TempList = new();
            List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<BalanceTracker> TrackerList = ConvertJsonToObject<List<BalanceTracker>>(Paths.BrokerageTracker);
            int index;
            long[] Transaction;

            //Add new entry if tracker does not exist
            for (int i = 0; i < BrokerageList.Count; i++)
            {
                index = TrackerList.FindIndex(a => a.Code == BrokerageList[i].BrokerageCode);
                if (index < 0)
                {
                    BalanceTracker tracker = new()
                    {
                        Code = BrokerageList[i].BrokerageCode,
                        Balance = 0
                    };
                    TrackerList.Add(tracker);
                    continue;
                }
            }

            //Find total transaction for each broker
            DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
            Transaction = new long[TrackerList.Count];
            for (int i = 0; i < TrackerList.Count; i++)
            {
                TempList = DailyReportList.FindAll(a => a.BrokerageCode == TrackerList[i].Code);
                double temp = 0;
                long gross = 0;
                for (int j = 0; j < TempList.Count; j++)
                {
                    temp += TempList[j].NetBrokerage;
                    gross += TempList[j].GrossBuy;
                    gross += TempList[j].GrossSell;
                }
                Transaction[i] = Convert.ToInt64(Math.Round(temp));
                //Transaction[i] = addMaterai(gross, Transaction[i], TrackerList[i].Code);
            }
            DrawGridBody();

            void DrawHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Initial Balance", font1, XBrushes.Black, new XRect(75, y, 170, 15), XStringFormats.Center);
                gfx.DrawString("Transaction", font1, XBrushes.Black, new XRect(245, y, 170, 15), XStringFormats.Center);
                gfx.DrawString("Final Balance", font1, XBrushes.Black, new XRect(415, y, 172, 15), XStringFormats.Center);
                gfx.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);
                y += 15;
            }
            void DrawGridBody()
            {
                for (int i = 0; i < TrackerList.Count; i++)
                {
                    gfx.DrawString(TrackerList[i].Code, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{TrackerList[i].Balance:n0}", font2, XBrushes.Black, new XRect(75, y, 170, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{Transaction[i]:n0}", font2, XBrushes.Black, new XRect(245, y, 170, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{TrackerList[i].Balance + Transaction[i]:n0}", font2, XBrushes.Black, new XRect(415, y, 170, 15), XStringFormats.CenterRight);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 740) DrawNewPage( );
                }
            }

            void DrawNewPage()
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 15;
            }

            for (int i = 0; i < TrackerList.Count; i++)
            {
                TrackerList[i].Balance += Transaction[i];
            }


            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            if (settings.AutoUpdateBalance) { WriteAsJson(Paths.BrokerageTracker, TrackerList); }
            SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"Balance-{transactionDate.ToString("dd-MM-yyy")}", document);
        }

        private void ShowBalanceCustomerPDF(DateTime transactionDate, DateTime dueDate)
        {
            DailyReportCollection DailyReports = ConvertJsonToObject<DailyReportCollection>($"{Paths.DailyReportBack}/{transactionDate.ToString("dd-MM-yyyy")}.json");
            if (DailyReports == null) { MessageBox.Show("Error: No transactions found \n Please ensure you have chosen the right date"); return; }

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Back End", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Daily Account Balance", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 105, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {transactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 105, 362, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 145, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {dueDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 145, 362, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawHeader();

            List<DailyReport> DailyReportList = DailyReports.DailyReports!;
            List<DailyReport> TempList = new();
            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BalanceTracker> TrackerList = ConvertJsonToObject<List<BalanceTracker>>(Paths.CustomerTracker);
            int index;
            long[] Transaction;

            //Add new entry if tracker does not exist
            for (int i = 0; i < CustomerList.Count; i++)
            {
                index = TrackerList.FindIndex(a => a.Code == CustomerList[i].CustomerCode);
                if (index < 0)
                {
                    BalanceTracker tracker = new()
                    {
                        Code = CustomerList[i].CustomerCode,
                        Balance = 0
                    };
                    TrackerList.Add(tracker);
                    continue;
                }
            }

            //Find total transaction for each customer
            DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ToList();
            Transaction = new long[TrackerList.Count];
            HashSet<string> BrokerageHash;
            List<CustomerInfo> customerDataList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            for (int i = 0; i < TrackerList.Count; i++)
            {
                TempList = DailyReportList.FindAll(a => a.CustomerCode == TrackerList[i].Code).OrderBy(a => a.BrokerageCode).ToList();
                double temp = 0;
                long gross = 0;
                BrokerageHash = new();
                string currentBrokerage = "null ishfrdohaw9dq83";
                for (int j = 0; j < TempList.Count; j++)
                {
                    if (currentBrokerage != TempList[j].BrokerageCode)
                    {
                        gross = 0;
                        currentBrokerage = TempList[j].BrokerageCode;
                    }
                    //Negative because a netbuy would result in balance loss
                    temp -= TempList[j].NetCustomer;
                    gross += TempList[j].GrossSell;
                    gross += TempList[j].GrossBuy;
                    if (gross >= Consts.MinGrossForMaterai && TempList[j].BrokerageCode.Length < 5)
                    {
                        BrokerageHash.Add(TempList[j].BrokerageCode);
                    }
                }
                try
                {
                    temp -= customerDataList.Find(a => a.CustomerCode == TrackerList[i].Code)!.Materai ? Consts.Materai * BrokerageHash.Count : 0;
                }
                catch (Exception)
                {
                    MessageBox.Show($"Could not find matching customer data: {TrackerList[i].Code}. Defaulting to no materai payment. Please check the database", "Error");
                }
                Transaction[i] = Convert.ToInt64(Math.Round(temp));
            }
            DrawGridBody();

            void DrawHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Initial Balance", font1, XBrushes.Black, new XRect(75, y, 170, 15), XStringFormats.Center);
                gfx.DrawString("Transaction", font1, XBrushes.Black, new XRect(245, y, 170, 15), XStringFormats.Center);
                gfx.DrawString("Final Balance", font1, XBrushes.Black, new XRect(415, y, 172, 15), XStringFormats.Center);
                gfx.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);
                y += 15;
            }
            void DrawGridBody()
            {
                for (int i = 0; i < TrackerList.Count; i++)
                {
                    if (TrackerList[i].Balance == 0) { continue; }
                    gfx.DrawString(TrackerList[i].Code, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{TrackerList[i].Balance:n0}", font2, XBrushes.Black, new XRect(75, y, 170, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{Transaction[i]:n0}", font2, XBrushes.Black, new XRect(245, y, 170, 15), XStringFormats.CenterRight);
                    TrackerList[i].Balance += Transaction[i];
                    gfx.DrawString($"{TrackerList[i].Balance:n0}", font2, XBrushes.Black, new XRect(415, y, 170, 15), XStringFormats.CenterRight);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 740) DrawNewPage();
                }
            }

            void DrawNewPage()
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 15;
            }

            Settings settings = new();
            if (settings.AutoUpdateBalance) { WriteAsJson(Paths.CustomerTracker, TrackerList); }
            SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"BalanceC-{transactionDate.ToString("dd-MM-yyy")}", document);
        }

        private void ShowDailyReportForm()
        {
            /*DataGridViewTextBoxColumn _CustomerCode = new();
            _CustomerCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _CustomerCode.DataPropertyName = "CustomerCode";
            _CustomerCode.FillWeight = 2F;
            _CustomerCode.HeaderText = "Code";
            _CustomerCode.MinimumWidth = 6;*/
            DataGridViewTextBoxColumn _BrokerageCode = new();
            _BrokerageCode.Name = "_Brokerage";
            _BrokerageCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _BrokerageCode.DataPropertyName = "BrokerageCode";
            _BrokerageCode.FillWeight = 2F;
            _BrokerageCode.HeaderText = "Code";
            _BrokerageCode.MinimumWidth = 6;
            DataGridViewTextBoxColumn _GrossBuy = new();
            _GrossBuy.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _GrossBuy.DataPropertyName = "GrossBuyAsString";
            _GrossBuy.FillWeight = 5F;
            _GrossBuy.HeaderText = "Gross Buy";
            _GrossBuy.MinimumWidth = 6;
            _GrossBuy.Name = "_ItemShownBuy";
            _GrossBuy.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DataGridViewTextBoxColumn _GrossSell = new();
            _GrossSell.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _GrossSell.DataPropertyName = "GrossSellAsString";
            _GrossSell.FillWeight = 5F;
            _GrossSell.HeaderText = "Gross Sell";
            _GrossSell.MinimumWidth = 6;
            _GrossSell.Name = "_ItemShownSell";
            _GrossSell.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DataGridViewTextBoxColumn _NetTransaction = new();
            _NetTransaction.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _NetTransaction.DataPropertyName = "NetBrokerageAsString";
            _NetTransaction.FillWeight = 5F;
            _NetTransaction.HeaderText = "Net Transaction";
            _NetTransaction.MinimumWidth = 6;
            _NetTransaction.Name = "_ItemShownSell";
            _NetTransaction.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

            List<DailyReport> dailyReportList = new();

            Form DailyReportForm = new()
            {
                Text = "Front Daily Form",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 710,
                Height = 600,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Transaction Date";
            TransactionDateLabel.SetBounds(10, 10, 230, 20);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Today;
            TransactionDate.SetBounds(350, 10, 230, 20);

            Label DueDateLabel = new();
            DueDateLabel.Text = "Due Date";
            DueDateLabel.SetBounds(10, 40, 230, 20);

            DateTimePicker DueDate = new();
            DueDate.Value = DateTime.Today.AddDays(2);
            if (DueDate.Value.DayOfWeek == DayOfWeek.Saturday || DueDate.Value.DayOfWeek == DayOfWeek.Sunday) { DueDate.Value = DueDate.Value.AddDays(2); }
            DueDate.SetBounds(350, 40, 230, 20);

            /*Label CustomerCodeLabel = new();
            CustomerCodeLabel.Text = "Code:";
            CustomerCodeLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.ComboBox CustomerCode = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try { for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); } }
            catch (Exception) { MessageBox.Show("Customer Data Not Found"); }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            CustomerCode.SetBounds(350, 70, 230, 20);*/

            Label BrokerageCodeLabel = new();
            BrokerageCodeLabel.Text = "Brokerage Code:";
            BrokerageCodeLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.ComboBox BrokerageCode = new();
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageCodeList = new();
            try { for (int i = 0; i < BrokerageInfoList.Count; i++) { BrokerageCodeList.Add(BrokerageInfoList[i].BrokerageCode!); } }
            catch (Exception) { MessageBox.Show("Brokerage Data Not Found"); }
            BrokerageCode.DataSource = BrokerageCodeList;
            BrokerageCode.DropDownStyle = ComboBoxStyle.DropDownList;
            BrokerageCode.SetBounds(350, 70, 230, 20);

            Label GrossBuyLabel = new();
            GrossBuyLabel.Text = "Gross Value Buy:";
            GrossBuyLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox GrossBuy = new();
            GrossBuy.SetBounds(350, 100, 230, 20);

            Label GrossSellLabel = new();
            GrossSellLabel.Text = "Gross Value Sell:";
            GrossSellLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox GrossSell = new();
            GrossSell.SetBounds(350, 130, 230, 20);

            Label NetTransactionLabel = new();
            NetTransactionLabel.Text = "Net Transaction:";
            NetTransactionLabel.SetBounds(10, 160, 230, 20);

            System.Windows.Forms.TextBox NetTransaction = new();
            NetTransaction.SetBounds(350, 160, 230, 20);

            DataGridView gridView = new();
            gridView.Columns.AddRange(new DataGridViewColumn[] {/* _CustomerCode, */_BrokerageCode, _GrossBuy, _GrossSell, _NetTransaction });
            gridView.DataSource = new List<DailyReport>();
            gridView.RowHeadersVisible = false;
            gridView.RowTemplate.Height = 20;
            gridView.AutoGenerateColumns = false;
            gridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            gridView.SetBounds(10, 190, 670, 300);
            SetDoubleBuffer(gridView, true);

            System.Windows.Forms.Button add = new();
            add.SetBounds(0, 0, 0, 0);

            System.Windows.Forms.Button clear = new();
            clear.Text = "Clear";
            clear.SetBounds(90, 510, 210, 30);

            System.Windows.Forms.Button Load = new();
            Load.Text = "Load";
            Load.DialogResult = DialogResult.OK;
            Load.SetBounds(380, 510, 210, 30);

            //Events
            DailyReportForm.KeyDown += CloseWhenEscaped;
            GrossBuy.TextChanged += UpdateLocaleString;
            GrossSell.TextChanged += UpdateLocaleString;
            NetTransaction.TextChanged += UpdateLocaleString;
            gridView.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex < 0) { return; }
                dailyReportList = EditDailyReport(s!, e, dailyReportList);
                gridView.DataSource = new List<DailyReport>();
                gridView.DataSource = dailyReportList;
                SaveDailyReportData(Paths.DailyReportFront, dailyReportList, TransactionDate.Value, DueDate.Value);
            };
            add.Click += (s, e) =>
            {
                long grossBuy = (GrossBuy.Text != "") ? Convert.ToInt64(GrossBuy.Text.Replace(",", "")) : 0;
                long grossSell = (GrossSell.Text != "") ? Convert.ToInt64(GrossSell.Text.Replace(",", "")) : 0;
                dailyReportList.Add(new DailyReport()
                {
                    //CustomerCode = CustomerCode.SelectedItem.ToString()!,
                    BrokerageCode = BrokerageCode.SelectedItem.ToString()!,
                    ShareName = "null",
                    GrossBuy = (GrossBuy.Text != "") ? Convert.ToInt64(GrossBuy.Text!.Replace(",", "")) : 0,
                    GrossSell = (GrossSell.Text != "") ? Convert.ToInt64(GrossSell.Text!.Replace(",", "")) : 0,
                    NetBrokerage = (NetTransaction.Text != "") ? Convert.ToInt64(NetTransaction.Text!.Replace(",", "")) : 0
                });
                SaveDailyReportData(Paths.DailyReportFront, dailyReportList, TransactionDate.Value, DueDate.Value);
                GrossBuy.Text = "";
                GrossSell.Text = "";
                NetTransaction.Text = "";
                GrossBuy.Focus();
                gridView.DataSource = new List<DailyReport>();
                gridView.DataSource = dailyReportList;
            };
            clear.Click += (s, e) =>
            {
                dailyReportList.Clear();
                gridView.DataSource = new List<DailyReport>();
                gridView.DataSource = dailyReportList;
            };
            Load.Click += (s, e) =>
            {
                string path = SelectFile(Paths.DailyReportFront, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                DailyReportCollection DailyReports = ConvertJsonToObject<DailyReportCollection>(path);
                try
                {
                    if (DailyReports.DailyReports!.Count == 0) { return; }
                }
                catch
                {
                    return;
                }
                TransactionDate.Value = DailyReports.TransactionDate;
                DueDate.Value = DailyReports.DueDate;
                gridView.DataSource = DailyReports.DailyReports;
                dailyReportList = DailyReports.DailyReports!;
            };

            DailyReportForm.Controls.Add(TransactionDateLabel);
            DailyReportForm.Controls.Add(TransactionDate);
            DailyReportForm.Controls.Add(DueDateLabel);
            DailyReportForm.Controls.Add(DueDate);
            //DailyReportForm.Controls.Add(CustomerCodelabel);
            //DailyReportForm.Controls.Add(CustomerCode);
            DailyReportForm.Controls.Add(BrokerageCodeLabel);
            DailyReportForm.Controls.Add(BrokerageCode);
            DailyReportForm.Controls.Add(GrossBuyLabel);
            DailyReportForm.Controls.Add(GrossBuy);
            DailyReportForm.Controls.Add(GrossSellLabel);
            DailyReportForm.Controls.Add(GrossSell);
            DailyReportForm.Controls.Add(NetTransactionLabel);
            DailyReportForm.Controls.Add(NetTransaction);
            DailyReportForm.Controls.Add(gridView);
            DailyReportForm.Controls.Add(add);
            DailyReportForm.Controls.Add(clear);
            DailyReportForm.Controls.Add(Load);

            DailyReportForm.AcceptButton = add;

            DailyReportForm.Show();
        }

        private List<DailyReport> EditDailyReport(object sender, DataGridViewCellEventArgs e, List<DailyReport> DailyReportList)
        {
            Form DailyReportEdit = new()
            {
                Text = "Edit",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 240,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            /*Label CustomerCodeLabel = new();
            CustomerCodeLabel.Text = "Code:";
            CustomerCodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox CustomerCode = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try { for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); } }
            catch (Exception) { MessageBox.Show("Customer Data Not Found"); }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            CustomerCode.SetBounds(250, 10, 230, 20);*/

            Label BrokerageCodeLabel = new();
            BrokerageCodeLabel.Text = "Code:";
            BrokerageCodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox BrokerageCode = new();
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageCodeList = new();
            try { for (int i = 0; i < BrokerageInfoList.Count; i++) { BrokerageCodeList.Add(BrokerageInfoList[i].BrokerageCode!); } }
            catch (Exception) { MessageBox.Show("Brokerage Data Not Found"); }
            BrokerageCode.DataSource = BrokerageCodeList;
            BrokerageCode.DropDownStyle = ComboBoxStyle.DropDownList;
            BrokerageCode.SetBounds(250, 10, 230, 20);

            Label GrossBuyLabel = new();
            GrossBuyLabel.Text = "Quantity Buy (Lot):";
            GrossBuyLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox GrossBuy = new();
            GrossBuy.Text = DailyReportList[e.RowIndex].GrossBuyAsString;
            GrossBuy.SetBounds(250, 40, 230, 20);

            Label GrossSellLabel = new();
            GrossSellLabel.Text = "Quantity Sell (Lot):";
            GrossSellLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox GrossSell = new();
            GrossSell.Text = DailyReportList[e.RowIndex].GrossSellAsString;
            GrossSell.SetBounds(250, 70, 230, 20);

            Label NetTransactionLabel = new();
            NetTransactionLabel.Text = "Net Transaction:";
            NetTransactionLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox NetTransaction = new();
            NetTransaction.Text = DailyReportList[e.RowIndex].NetBrokerageAsString;
            NetTransaction.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button edit = new();
            edit.Text = "OK";
            edit.DialogResult = DialogResult.OK;
            edit.SetBounds(100, 145, 105, 40);

            System.Windows.Forms.Button delete = new();
            delete.Text = "DELETE";
            delete.DialogResult = DialogResult.No;
            delete.SetBounds(305, 145, 105, 40);

            //DailyReportEdit.Controls.Add(CustomerCodeLabel);
            //DailyReportEdit.Controls.Add(CustomerCode);
            DailyReportEdit.Controls.Add(BrokerageCodeLabel);
            DailyReportEdit.Controls.Add(BrokerageCode);
            DailyReportEdit.Controls.Add(GrossBuyLabel);
            DailyReportEdit.Controls.Add(GrossBuy);
            DailyReportEdit.Controls.Add(GrossSellLabel);
            DailyReportEdit.Controls.Add(GrossSell);
            DailyReportEdit.Controls.Add(NetTransactionLabel);
            DailyReportEdit.Controls.Add(NetTransaction);
            DailyReportEdit.Controls.Add(edit);
            DailyReportEdit.Controls.Add(delete);

            //int CustomerIndex = CustomerCodeList.FindIndex(a => a.Contains(DailyReportList[e.RowIndex].BrokerageCode!));
            //CustomerIndex = CustomerIndex < 0 ? 0 : CustomerIndex;
            int BrokerageIndex = BrokerageCodeList.FindIndex(a => a.Contains(DailyReportList[e.RowIndex].BrokerageCode!));
            BrokerageIndex = BrokerageIndex < 0 ? 0 : BrokerageIndex;

            GrossBuy.TextChanged += UpdateLocaleString;
            GrossSell.TextChanged += UpdateLocaleString;
            NetTransaction.TextChanged += UpdateLocaleString;
            DailyReportEdit.Shown += (s, ev) => { /*CustomerCode.SelectedIndex = CustomerIndex;*/ BrokerageCode.SelectedIndex = BrokerageIndex; };
            DailyReportEdit.KeyDown += CloseWhenEscaped;

            DialogResult result = DailyReportEdit.ShowDialog();

            if (result == DialogResult.OK)
            {
                DailyReportList[e.RowIndex] = new DailyReport()
                {
                    //CustomerCode = CustomerCode.SelectedItem.ToString()!,
                    BrokerageCode = BrokerageCode.SelectedItem.ToString()!,
                    ShareName = "null",
                    GrossBuy = GrossBuy.Text != "" ? Convert.ToInt64(GrossBuy.Text!.Replace(",", "")) : 0,
                    GrossSell = GrossSell.Text != "" ? Convert.ToInt64(GrossSell.Text!.Replace(",", "")) : 0,
                    NetBrokerage = NetTransaction.Text != "" ? Convert.ToInt64(NetTransaction.Text!.Replace(",", "")) : 0
                };
                return DailyReportList;
            }

            else if (result == DialogResult.No)
            {
                DailyReportList.RemoveAt(e.RowIndex);
                return DailyReportList;
            }

            return DailyReportList;
        }

        static private void SaveDailyReportData(string Path, List<DailyReport> DailyReportList, DateTime transactionDate, DateTime dueDate)
        {
            DailyReportCollection dailyReportCollection = new()
            {
                TransactionDate = transactionDate,
                DueDate = dueDate,
                DailyReports = DailyReportList
            };
            WriteAsJson($"{Path}/{transactionDate.ToString("dd-MM-yyyy")}.json", dailyReportCollection);
        }

        static private void SavePersonelTracker(List<DailyReport> DailyReportList, List<string> OtherCode)
        {
            List<PersonelTracker> PersonelTrackerList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);
            for (int i = 0; i < DailyReportList.Count; i++)
            {
                int j = PersonelTrackerList.FindIndex(a => a.ShareName == DailyReportList[i].ShareName && a.BrokerageCode == DailyReportList[i].BrokerageCode && a.CustomerCode == DailyReportList[i].CustomerCode);
                if (j == -1)
                {
                    PersonelTracker personel = new()
                    {
                        CustomerCode = DailyReportList[i].CustomerCode,
                        BrokerageCode = DailyReportList[i].BrokerageCode,
                        ShareName = DailyReportList[i].ShareName,
                        Stock = DailyReportList[i].QtyBuy - DailyReportList[i].QtySell
                    };
                    PersonelTrackerList.Add(personel);
                }
                else
                {
                    PersonelTrackerList[j].Stock += DailyReportList[i].QtyBuy - DailyReportList[i].QtySell;
                }
            }
            WriteAsJson(Paths.PersonelTracker, PersonelTrackerList);
        }

        private void ShowPersonelTracker()
        {
            DataGridViewTextBoxColumn _CustomerCode = new();
            _CustomerCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _CustomerCode.DataPropertyName = "CustomerCode";
            _CustomerCode.FillWeight = 2F;
            _CustomerCode.HeaderText = "Customer Code";
            _CustomerCode.MinimumWidth = 6;
            _CustomerCode.Name = "_CustomerCode";
            DataGridViewTextBoxColumn _Code = new();
            _Code.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Code.DataPropertyName = "BrokerageCode";
            _Code.FillWeight = 2F;
            _Code.HeaderText = "Brokerage Code";
            _Code.MinimumWidth = 6;
            _Code.Name = "_Code";
            DataGridViewTextBoxColumn _Share = new();
            _Share.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Share.DataPropertyName = "ShareName";
            _Share.FillWeight = 2F;
            _Share.HeaderText = "Share";
            _Share.MinimumWidth = 6;
            _Share.Name = "_Share";
            DataGridViewTextBoxColumn _Stock = new();
            _Stock.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Stock.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            _Stock.DataPropertyName = "StockAsString";
            _Stock.FillWeight = 3F;
            _Stock.HeaderText = "Stock (Share)";
            _Stock.MinimumWidth = 6;
            _Stock.Name = "_Stock";

            List<PersonelTracker> PersonelTrackers = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);

            Form PersonelForm = new()
            {
                Text = "Edit Stock",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 560,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            DataGridView dataGridView = new();
            dataGridView.Columns.AddRange(new DataGridViewColumn[] { _CustomerCode, _Code, _Share, _Stock });
            dataGridView.RowHeadersVisible = false;
            dataGridView.DataSource = PersonelTrackers;
            dataGridView.AutoGenerateColumns = false;
            dataGridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView.SetBounds(10, 10, 470, 430);
            SetDoubleBuffer(dataGridView, true);

            System.Windows.Forms.Button Add = new();
            Add.Text = "Add";
            Add.SetBounds(200, 465, 110, 40);

            dataGridView.CellDoubleClick += EditPersonelTracker!;
            PersonelForm.KeyDown += CloseWhenEscaped;
            Add.Click += (s, e) => { AddPersonelTracker(dataGridView); };

            PersonelForm.Controls.Add(dataGridView);
            PersonelForm.Controls.Add(Add);

            PersonelForm.Show();
        }

        private void AddPersonelTracker(DataGridView dataGridView)
        {
            List<PersonelTracker> PersonelTrackers = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);

            Form DailyReportAdd = new()
            {
                Text = "Add",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 240,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label CustomerCodeLabel = new();
            CustomerCodeLabel.Text = "Customer Code:";
            CustomerCodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox CustomerCode = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerList = new();
            for (int i = 0; i < CustomerInfoList.Count; i++)
            {
                CustomerList.Add(CustomerInfoList[i].CustomerCode!);
            }
            CustomerCode.DataSource = CustomerList;
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            CustomerCode.SetBounds(250, 10, 230, 20);

            Label CodeLabel = new();
            CodeLabel.Text = "Brokerage Code:";
            CodeLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.ComboBox Code = new();
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageList = new();
            for (int i = 0; i < BrokerageInfoList.Count; i++)
            {
                BrokerageList.Add(BrokerageInfoList[i].BrokerageCode!);
            }
            Code.DataSource = BrokerageList;
            Code.DropDownStyle = ComboBoxStyle.DropDownList;
            Code.SetBounds(250, 40, 230, 20);

            Label ShareNameLabel = new();
            ShareNameLabel.Text = "Share:";
            ShareNameLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox ShareName = new();
            ShareName.SetBounds(250, 70, 230, 20);

            Label StockLabel = new();
            StockLabel.Text = "Stock";
            StockLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox Stock = new();
            Stock.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button add = new();
            add.Text = "Add";
            DailyReportAdd.AcceptButton = add;
            add.DialogResult = DialogResult.OK;
            add.SetBounds(200, 145, 110, 40);

            DailyReportAdd.Controls.Add(CustomerCodeLabel);
            DailyReportAdd.Controls.Add(CustomerCode);
            DailyReportAdd.Controls.Add(CodeLabel);
            DailyReportAdd.Controls.Add(Code);
            DailyReportAdd.Controls.Add(ShareNameLabel);
            DailyReportAdd.Controls.Add(ShareName);
            DailyReportAdd.Controls.Add(StockLabel);
            DailyReportAdd.Controls.Add(Stock);
            DailyReportAdd.Controls.Add(add);

            DailyReportAdd.KeyDown += CloseWhenEscaped;
            Stock.TextChanged += UpdateLocaleString;

            DialogResult result = DailyReportAdd.ShowDialog();
            if (result == DialogResult.OK)
            {
                long stock = Stock.Text == "" ? 0 : Convert.ToInt64(Stock.Text!.Replace(",", ""));
                PersonelTrackers.Add(new PersonelTracker()
                {
                    CustomerCode = CustomerCode.SelectedItem.ToString(),
                    BrokerageCode = Code.SelectedItem.ToString(),
                    ShareName = ShareName.Text,
                    Stock = stock
                });
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;

            }
        }

        private void EditPersonelTracker(object sender, DataGridViewCellEventArgs e)
        {
            int row = e.RowIndex;
            DataGridView dataGridView = (DataGridView)sender;
            if (row < 0) { SortPersonelTracker(dataGridView); return; }
            List<PersonelTracker> PersonelTrackers = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);
            PersonelTracker TrackerInfo = PersonelTrackers[e.RowIndex];

            Form DailyReportEdit = new()
            {
                Text = "Edit",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 240,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label CustomerCodeLabel = new();
            CustomerCodeLabel.Text = "Customer Code:";
            CustomerCodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox CustomerCode = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerList = new();
            for (int i = 0; i < CustomerInfoList.Count; i++)
            {
                CustomerList.Add(CustomerInfoList[i].CustomerCode!);
            }
            CustomerCode.DataSource = CustomerList;
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            CustomerCode.SetBounds(250, 10, 230, 20);

            Label CodeLabel = new();
            CodeLabel.Text = "Brokerage Code:";
            CodeLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.ComboBox Code = new();
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageList = new();
            for (int i = 0; i < BrokerageInfoList.Count; i++)
            {
                BrokerageList.Add(BrokerageInfoList[i].BrokerageCode!);
            }
            Code.DataSource = BrokerageList;
            Code.DropDownStyle = ComboBoxStyle.DropDownList;
            Code.SetBounds(250, 40, 230, 20);

            Label ShareNameLabel = new();
            ShareNameLabel.Text = "Share:";
            ShareNameLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox ShareName = new();
            ShareName.Text = TrackerInfo.ShareName;
            ShareName.SetBounds(250, 70, 230, 20);

            Label StockLabel = new();
            StockLabel.Text = "Stock";
            StockLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox Stock = new();
            Stock.Text = TrackerInfo.StockAsString;
            Stock.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button edit = new();
            edit.Text = "Edit";
            DailyReportEdit.AcceptButton = edit;
            edit.DialogResult = DialogResult.OK;
            edit.SetBounds(100, 145, 105, 40);

            System.Windows.Forms.Button delete = new();
            delete.Text = "DELETE";
            delete.DialogResult = DialogResult.No;
            delete.SetBounds(305, 145, 105, 40);

            System.Windows.Forms.Button up = new();
            up.Text = "˄";
            up.UseCompatibleTextRendering = true;
            up.SetBounds(470, 145, 20, 20);

            System.Windows.Forms.Button down = new();
            down.Text = "˅";
            down.UseCompatibleTextRendering = true;
            down.Padding = Padding.Empty;
            down.SetBounds(470, 165, 20, 20);

            DailyReportEdit.Controls.Add(CustomerCodeLabel);
            DailyReportEdit.Controls.Add(CustomerCode);
            DailyReportEdit.Controls.Add(CodeLabel);
            DailyReportEdit.Controls.Add(Code);
            DailyReportEdit.Controls.Add(ShareNameLabel);
            DailyReportEdit.Controls.Add(ShareName);
            DailyReportEdit.Controls.Add(StockLabel);
            DailyReportEdit.Controls.Add(Stock);
            DailyReportEdit.Controls.Add(edit);
            DailyReportEdit.Controls.Add(delete);
            DailyReportEdit.Controls.Add(up);
            DailyReportEdit.Controls.Add(down);

            int CustomerIndex;
            int BrokerIndex;
            if (TrackerInfo.BrokerageCode == null) { BrokerIndex = 0; }
            else
            {
                BrokerIndex = BrokerageList.FindIndex(a => a.Contains(TrackerInfo.BrokerageCode!));
                BrokerIndex = BrokerIndex < 0 ? 0 : BrokerIndex;
            }
            if (TrackerInfo.BrokerageCode == null) { CustomerIndex = 0; }
            else
            {
                CustomerIndex = CustomerList.FindIndex(a => a.Contains(TrackerInfo.CustomerCode!));
                CustomerIndex = CustomerIndex < 0 ? 0 : CustomerIndex;
            }

            DailyReportEdit.Load += (s, e) => { Code.SelectedIndex = BrokerIndex; CustomerCode.SelectedIndex = CustomerIndex; };
            DailyReportEdit.KeyDown += CloseWhenEscaped;
            Stock.TextChanged += UpdateLocaleString;
            up.Click += (s, e) =>
            {
                if (row == 0) { return; }
                PersonelTracker temp = PersonelTrackers[row];
                PersonelTrackers[row] = PersonelTrackers[row - 1];
                PersonelTrackers[row - 1] = temp;
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;
                dataGridView.Rows[0].Cells[0].Selected = false;
                row--;
                dataGridView.Rows[row].Cells[0].Selected = true;
            };
            down.Click += (s, e) =>
            {
                if (row == PersonelTrackers.Count - 1) { return; }
                PersonelTracker temp = PersonelTrackers[row];
                PersonelTrackers[row] = PersonelTrackers[row + 1];
                PersonelTrackers[row + 1] = temp;
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;
                dataGridView.Rows[0].Cells[0].Selected = false;
                row++;
                dataGridView.Rows[row].Cells[0].Selected = true;
            };

            DialogResult result = DailyReportEdit.ShowDialog();
            if (result == DialogResult.OK)
            {
                long stock = Stock.Text == "" ? 0 : Convert.ToInt64(Stock.Text!.Replace(",", ""));
                PersonelTrackers[e.RowIndex] = new PersonelTracker() { CustomerCode = CustomerCode.SelectedItem.ToString(), BrokerageCode = Code.SelectedItem.ToString(), ShareName = ShareName.Text, Stock = stock };
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;

            }
            if (result == DialogResult.No)
            {
                PersonelTrackers.RemoveAt(e.RowIndex);
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;
            }
        }

        private void SortPersonelTracker(DataGridView dataGridView)
        {
            List<PersonelTracker> PersonelList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);
            PersonelList = PersonelList.OrderBy(a => a.CustomerCode).ThenBy(a => a.ShareName).ThenBy(a => a.BrokerageCode).ToList();
            dataGridView.DataSource = PersonelList;
            WriteAsJson(Paths.PersonelTracker, PersonelList);
        }

        private void ShowCustomerTracker()
        {
            DataGridViewTextBoxColumn _CustomerCode = new();
            _CustomerCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _CustomerCode.DataPropertyName = "Code";
            _CustomerCode.FillWeight = 2F;
            _CustomerCode.HeaderText = "Customer Code";
            _CustomerCode.MinimumWidth = 6;
            _CustomerCode.Name = "_CustomerCode";
            DataGridViewTextBoxColumn _Balance = new();
            _Balance.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Balance.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            _Balance.DataPropertyName = "BalanceAsString";
            _Balance.FillWeight = 6F;
            _Balance.HeaderText = "Balance";
            _Balance.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
            _Balance.MinimumWidth = 6;
            _Balance.Name = "_Stock";

            List<BalanceTracker> CustomerTracker = ConvertJsonToObject<List<BalanceTracker>>(Paths.CustomerTracker);
            List<CustomerInfo> customerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            for (int i = 0; i < customerList.Count; i++)
            {
                int index = CustomerTracker.FindIndex(a => a.Code == customerList[i].CustomerCode);
                if (index == -1) { CustomerTracker.Add(new BalanceTracker() { Code = customerList[i].CustomerCode, Balance = 0 }); }
            }
            for (int i = 0; i < CustomerTracker.Count; i++)
            {
                if (CustomerTracker.Count == customerList.Count) { break; }
                int index = customerList.FindIndex(a => a.CustomerCode == CustomerTracker[i].Code);
                if (index == -1) { CustomerTracker.RemoveAt(i); }
            }
            WriteAsJson(Paths.CustomerTracker, CustomerTracker);

            Form PersonelForm = new()
            {
                Text = "Balance Customer",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 495,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            DataGridView dataGridView = new();
            dataGridView.Columns.AddRange(new DataGridViewColumn[] { _CustomerCode, _Balance });
            dataGridView.RowHeadersVisible = false;
            dataGridView.DataSource = CustomerTracker;
            dataGridView.RowTemplate.Height = 20;
            dataGridView.AutoGenerateColumns = false;
            dataGridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView.SetBounds(10, 10, 470, 430);
            SetDoubleBuffer(dataGridView, true);

            dataGridView.CellDoubleClick += (s, e) => { EditCustomerTrackers(s!, e, CustomerTracker); };
            PersonelForm.KeyDown += CloseWhenEscaped;

            PersonelForm.Controls.Add(dataGridView);

            PersonelForm.Show();
        }

        private void EditCustomerTrackers(object sender, DataGridViewCellEventArgs e, List<BalanceTracker> customerTrackers)
        {
            int row = e.RowIndex;
            DataGridView dataGridView = (DataGridView)sender;
            if (row < 0)
            {
                customerTrackers.Sort((a, b) => a.Code!.CompareTo(b.Code));
                dataGridView.DataSource = null;
                dataGridView.DataSource = customerTrackers; return;
            }

            Form form = new Form()
            {
                Text = $"{customerTrackers[row].Code} Balance",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 150,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label BalanceLabel = new();
            BalanceLabel.Text = "Balance";
            BalanceLabel.SetBounds(10, 10, 220, 20);

            System.Windows.Forms.TextBox Balance = new();
            Balance.Text = customerTrackers[row].BalanceAsString;
            Balance.SetBounds(230, 10, 250, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Edit";
            Compile.DialogResult = DialogResult.OK;
            form.AcceptButton = Compile;
            Compile.SetBounds(200, 50, 110, 40);

            form.Controls.Add(BalanceLabel);
            form.Controls.Add(Balance);
            form.Controls.Add(Compile);

            Balance.TextChanged += UpdateLocaleString;

            if (form.ShowDialog() == DialogResult.OK)
            {
                long bal = Balance.Text == "" ? 0 : Convert.ToInt64(Balance.Text!.Replace(",", ""));
                customerTrackers[row].Balance = bal;
                dataGridView.DataSource = null;
                dataGridView.DataSource = customerTrackers;
                WriteAsJson(Paths.CustomerTracker, customerTrackers);
            }
        }

        private void ShowBrokerageTracker()
        {
            DataGridViewTextBoxColumn _BrokerageCode = new();
            _BrokerageCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _BrokerageCode.DataPropertyName = "Code";
            _BrokerageCode.FillWeight = 2F;
            _BrokerageCode.HeaderText = "Brokerage Code";
            _BrokerageCode.MinimumWidth = 6;
            _BrokerageCode.Name = "_CustomerCode";
            DataGridViewTextBoxColumn _Balance = new();
            _Balance.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Balance.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            _Balance.DataPropertyName = "BalanceAsString";
            _Balance.FillWeight = 6F;
            _Balance.HeaderText = "Balance";
            _Balance.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
            _Balance.MinimumWidth = 6;
            _Balance.Name = "_Stock";

            List<BalanceTracker> BrokerageTrackers = ConvertJsonToObject<List<BalanceTracker>>(Paths.BrokerageTracker);
            List<BrokerageInfo> brokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            for (int i = 0; i < brokerageList.Count; i++)
            {
                int index = BrokerageTrackers.FindIndex(a => a.Code == brokerageList[i].BrokerageCode);
                if (index == -1) { BrokerageTrackers.Add(new BalanceTracker() { Code = brokerageList[i].BrokerageCode, Balance = 0 }); }
            }
            for (int i = 0; i < BrokerageTrackers.Count; i++)
            {
                if (BrokerageTrackers.Count == brokerageList.Count) { break; }
                int index = brokerageList.FindIndex(a => a.BrokerageCode == BrokerageTrackers[i].Code);
                if (index == -1) { BrokerageTrackers.RemoveAt(i); }
            }

            Form PersonelForm = new()
            {
                Text = "Balance Brokerage",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 495,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            DataGridView dataGridView = new();
            dataGridView.Columns.AddRange(new DataGridViewColumn[] { _BrokerageCode, _Balance });
            dataGridView.RowHeadersVisible = false;
            dataGridView.DataSource = BrokerageTrackers;
            dataGridView.RowTemplate.Height = 20;
            dataGridView.AutoGenerateColumns = false;
            dataGridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView.SetBounds(10, 10, 470, 430);
            SetDoubleBuffer(dataGridView, true);

            dataGridView.CellDoubleClick += (s, e) => { EditBrokerageTrackers(s!, e, BrokerageTrackers); };
            PersonelForm.KeyDown += CloseWhenEscaped;

            PersonelForm.Controls.Add(dataGridView);

            PersonelForm.Show();
        }

        private void EditBrokerageTrackers(object sender, DataGridViewCellEventArgs e, List<BalanceTracker> brokerageTrackers)
        {
            int row = e.RowIndex;
            DataGridView dataGridView = (DataGridView)sender;
            if (row < 0)
            {
                brokerageTrackers.Sort((a, b) => a.Code!.CompareTo(b.Code));
                dataGridView.DataSource = null;
                dataGridView.DataSource = brokerageTrackers; return;
            }

            Form form = new Form()
            {
                Text = $"{brokerageTrackers[row].Code} Balance",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 150,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label BalanceLabel = new();
            BalanceLabel.Text = "Balance";
            BalanceLabel.SetBounds(10, 10, 220, 20);

            System.Windows.Forms.TextBox Balance = new();
            Balance.Text = brokerageTrackers[row].BalanceAsString;
            Balance.SetBounds(230, 10, 250, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Edit";
            Compile.DialogResult = DialogResult.OK;
            form.AcceptButton = Compile;
            Compile.SetBounds(200, 50, 110, 40);

            form.Controls.Add(BalanceLabel);
            form.Controls.Add(Balance);
            form.Controls.Add(Compile);

            Balance.TextChanged += UpdateLocaleString;

            if (form.ShowDialog() == DialogResult.OK)
            {
                long bal = Balance.Text == "" ? 0 : Convert.ToInt64(Balance.Text!.Replace(",", ""));
                brokerageTrackers[row].Balance = bal;
                dataGridView.DataSource = null;
                dataGridView.DataSource = brokerageTrackers;
                WriteAsJson(Paths.BrokerageTracker, brokerageTrackers);
            }
        }

        private bool DailyReportStockPDF(List<DailyReport> DailyReportList, DateTime TransactionDate = new(), DateTime DueDate = new())
        {
            if (TransactionDate == new DateTime())
            {
                TransactionDate = DateTime.Today;
                DueDate = TransactionDate.AddDays(2);
                if (DueDate.DayOfWeek == DayOfWeek.Saturday || DueDate.DayOfWeek == DayOfWeek.Saturday) { DueDate.AddDays(2); }
            }
            string ItemCompiled = "Quantity (Lot)";

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Back End", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Daily Report [Quantity (Lot)]", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);

            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 125, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {TransactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 125, 412, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 165, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {DueDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 165, 412, 40), XStringFormats.CenterLeft);

            int y = 210;
            DrawGridHeader();
            DrawGridBody();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            return SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"\\Back-{ItemCompiled}-{TransactionDate.ToString("dd-MMM-yyy")}", document);

            void DrawGridHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 50, 15), XStringFormats.Center);
                gfx.DrawString("Share", font1, XBrushes.Black, new XRect(75, y, 50, 15), XStringFormats.Center);
                gfx.DrawString("Initial Stock", font1, XBrushes.Black, new XRect(125, y, 100, 15), XStringFormats.Center);
                gfx.DrawString("Quantity Buy (Lot)", font1, XBrushes.Black, new XRect(235, y, 100, 15), XStringFormats.Center);
                gfx.DrawString("Quantity Sell (Lot)", font1, XBrushes.Black, new XRect(345, y, 100, 15), XStringFormats.Center);
                gfx.DrawString("Current Stock", font1, XBrushes.Black, new XRect(455, y, 127, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody(int j = 0)
            {
                List<PersonelTracker> personelTrackerList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);

                for (int i = 0; i < DailyReportList.Count; i++)
                {
                    int index = personelTrackerList.FindIndex(a => a.BrokerageCode == DailyReportList[i].BrokerageCode && a.CustomerCode == DailyReportList[i].CustomerCode && a.ShareName == DailyReportList[i].ShareName);
                    if (index == -1)
                    {
                        personelTrackerList.Add(new PersonelTracker
                        {
                            CustomerCode = DailyReportList[i].CustomerCode,
                            BrokerageCode = DailyReportList[i].BrokerageCode,
                            ShareName = DailyReportList[i].ShareName,
                            Stock = 0
                        });
                    }
                }

                WriteAsJson(Paths.PersonelTracker, personelTrackerList);

                DailyReport? dailyReport = new();
                personelTrackerList = personelTrackerList.OrderBy(a => a.CustomerCode).ThenBy(a => a.ShareName).ThenBy(a => a.BrokerageCode).ToList();
                string InitialAsString;
                string QtyBuyAsString;
                string QtySellAsString;
                string QtyFinalAsString;
                for (int i = j; i < personelTrackerList.Count; i++)
                {
                    if (i == 0 || personelTrackerList[i].CustomerCode != personelTrackerList[i - 1].CustomerCode || personelTrackerList[i].ShareName != personelTrackerList[i - 1].ShareName)
                    {
                        dailyReport.QtyBuy = 0;
                        dailyReport.QtySell = 0;
                        List<DailyReport> dailyReports = DailyReportList.FindAll(a => a.CustomerCode == personelTrackerList[i].CustomerCode && a.ShareName == personelTrackerList[i].ShareName)!;
                        for (int k = 0; k < dailyReports.Count; k++)
                        {
                            dailyReport.QtyBuy += dailyReports[k].QtyBuy;
                            dailyReport.QtySell += dailyReports[k].QtySell;
                        }
                        long stockCustomer = 0;
                        int index = personelTrackerList.FindIndex(a => a.CustomerCode == personelTrackerList[i].CustomerCode && a.ShareName == personelTrackerList[i].ShareName);
                        for (int k = index; k < personelTrackerList.Count; k++)
                        {
                            if (personelTrackerList[k].CustomerCode == personelTrackerList[i].CustomerCode && personelTrackerList[k].ShareName == personelTrackerList[i].ShareName) { stockCustomer += personelTrackerList[k].Stock; }
                            else { break; }
                        }

                        InitialAsString = stockCustomer % 100 == 0 ? $"{stockCustomer / 100:n0}" : $"{Convert.ToDecimal(stockCustomer) / 100:n2}";
                        QtyBuyAsString = dailyReport.QtyBuy % 100 == 0 ? $"{dailyReport.QtyBuy / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy) / 100:n2}";
                        QtySellAsString = dailyReport.QtySell % 100 == 0 ? $"{dailyReport.QtySell / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtySell) / 100:n2}";
                        QtyFinalAsString = (dailyReport.QtyBuy - dailyReport.QtySell + stockCustomer) % 100 == 0 ? $"{(dailyReport.QtyBuy - dailyReport.QtySell + stockCustomer) / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy - dailyReport.QtySell + stockCustomer) / 100:n2}";
                        gfx.DrawString(personelTrackerList[i].CustomerCode, font2, XBrushes.Black, new XRect(25, y, 50, 15), XStringFormats.CenterLeft);
                        gfx.DrawString(personelTrackerList[i].ShareName, font2, XBrushes.Black, new XRect(75, y, 50, 15), XStringFormats.Center);
                        gfx.DrawString(InitialAsString, font2, XBrushes.Black, new XRect(125, y, 100, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtyBuyAsString, font2, XBrushes.Black, new XRect(235, y, 100, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtySellAsString, font2, XBrushes.Black, new XRect(345, y, 100, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtyFinalAsString, font2, XBrushes.Black, new XRect(455, y, 127, 15), XStringFormats.CenterRight);
                        gfx.DrawLine(XPens.Black, 25, y, 587, y);
                        y += 15;
                    }

                    FindCustomer();
                    void FindCustomer(int target = 0)
                    {
                        dailyReport = new();
                        List<DailyReport> dailyReports = DailyReportList.FindAll(a => a.CustomerCode == personelTrackerList[i].CustomerCode && a.BrokerageCode == personelTrackerList[i].BrokerageCode && a.ShareName == personelTrackerList[i].ShareName)!;
                        for (int k = 0; k < dailyReports.Count; k++)
                        {
                            dailyReport.QtyBuy += dailyReports[k].QtyBuy;
                            dailyReport.QtySell += dailyReports[k].QtySell;
                        }
                    }

                    InitialAsString = personelTrackerList[i].Stock % 100 == 0 ? $"{personelTrackerList[i].Stock / 100:n0}" : $"{Convert.ToDecimal(personelTrackerList[i].Stock) / 100:n2}";
                    QtyBuyAsString = dailyReport.QtyBuy % 100 == 0 ? $"{dailyReport.QtyBuy / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy) / 100:n2}";
                    QtySellAsString = dailyReport.QtySell % 100 == 0 ? $"{dailyReport.QtySell / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtySell) / 100:n2}";
                    QtyFinalAsString = (dailyReport.QtyBuy - dailyReport.QtySell + personelTrackerList[i].Stock) % 100 == 0 ? $"{(dailyReport.QtyBuy - dailyReport.QtySell + personelTrackerList[i].Stock) / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy - dailyReport.QtySell + personelTrackerList[i].Stock) / 100:n2}";
                    gfx.DrawString(personelTrackerList[i].BrokerageCode, font2, XBrushes.Black, new XRect(35, y, 40, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(personelTrackerList[i].ShareName, font2, XBrushes.Black, new XRect(75, y, 50, 15), XStringFormats.Center);
                    gfx.DrawString(InitialAsString, font2, XBrushes.Black, new XRect(125, y, 100, 15), XStringFormats.CenterRight);
                    gfx.DrawString(QtyBuyAsString, font2, XBrushes.Black, new XRect(235, y, 100, 15), XStringFormats.CenterRight);
                    gfx.DrawString(QtySellAsString, font2, XBrushes.Black, new XRect(345, y, 100, 15), XStringFormats.CenterRight);
                    gfx.DrawString(QtyFinalAsString, font2, XBrushes.Black, new XRect(455, y, 127, 15), XStringFormats.CenterRight);
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    y += 15;
                    if (y > 710) { DrawNewPage(i + 1); return; }
                }
            }

            void DrawNewPage(int j)
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(document, gfx);
                y = 25;
                DrawGridBody(j);
            }
        }

        private void DailyReportCashflowPDF(List<DailyReport> DailyReportList, DateTime TransactionDate = new(), DateTime DueDate = new())
        {
            if (TransactionDate == new DateTime())
            {
                TransactionDate = DateTime.Today;
                DueDate = TransactionDate.AddDays(2);
                if (DueDate.DayOfWeek == DayOfWeek.Saturday || DueDate.DayOfWeek == DayOfWeek.Saturday) { DueDate.AddDays(2); }
            }

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Back End", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Daily Report [Cashflow]", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);

            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 125, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {TransactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 125, 412, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 165, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {DueDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 165, 412, 40), XStringFormats.CenterLeft);

            int y = 210;
            long NetCashFlow = 0;
            long GrossBuy = 0;
            long GrossSell = 0;
            string CompletedCode = "null";
            DrawGridHeader();
            DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ToList();
            DrawGridBodyCustomer();
            DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
            DrawGridBodyBrokerage();
            SaveDailyReportData(Paths.DailyReportBack, DailyReportList, TransactionDate, DueDate);

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"\\Back-Cashflow-{TransactionDate:dd-MMM-yyy}", document);

            void DrawGridHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.Center);
                gfx.DrawString("Net Buy", font1, XBrushes.Black, new XRect(65, y, 65, 15), XStringFormats.Center);
                gfx.DrawString("Net Sell", font1, XBrushes.Black, new XRect(130, y, 65, 15), XStringFormats.Center);
                gfx.DrawString("Gross Amount", font1, XBrushes.Black, new XRect(195, y, 65, 15), XStringFormats.Center);
                gfx.DrawString("Net Transaction", font1, XBrushes.Black, new XRect(260, y, 65, 15), XStringFormats.Center);
                gfx.DrawString("Bank Details", font1, XBrushes.Black, new XRect(325, y, 212, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBodyCustomer(int j = 0)
            {
                CompanyData companyData = parseCompanyData();
                List<CustomerInfo> customerDataList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                HashSet<string> BrokerageHash;
                DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ThenBy(a => a.BrokerageCode).ToList();
                for (int i = j; i < DailyReportList.Count; i++)
                {
                    if (CompletedCode == DailyReportList[i].CustomerCode) { continue; }
                    CompletedCode = DailyReportList[i].CustomerCode;
                    double temp = 0;
                    double gbuy = 0;
                    double gsell = 0;
                    double gross = 0;
                    string currentBrokerage = "null ishfrdohaw9dq83";
                    BrokerageHash = new();
                    Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                    for (int k = i; k < DailyReportList.Count; k++)
                    {
                        if (DailyReportList[k].CustomerCode != CompletedCode) { break; }
                        if (currentBrokerage != DailyReportList[k].BrokerageCode)
                        {
                            gross = 0;
                            currentBrokerage = DailyReportList[k].BrokerageCode;
                        }
                        temp += DailyReportList[k].NetCustomer;
                        gbuy += DailyReportList[k].GrossBuy;
                        gsell += DailyReportList[k].GrossSell;
                        gross += DailyReportList[k].GrossBuy + DailyReportList[k].GrossSell;
                        if ((gross >= Consts.MinGrossForMaterai || settings.AlwaysApplyMaterai) && DailyReportList[k].BrokerageCode.Length < 5)
                        {
                            BrokerageHash.Add(DailyReportList[k].BrokerageCode);
                        }
                    }
                    try
                    {
                        Console.WriteLine("Hash: " + BrokerageHash.Count);
                        temp += customerDataList.Find(a => a.CustomerCode == CompletedCode)!.Materai && settings.IncludeMateraiInCashflow ? Consts.Materai * BrokerageHash.Count : 0;
                    }
                    catch (Exception)
                    {
                        MessageBox.Show($"Could not find matching customer data: {DailyReportList[i].CustomerCode}. Defaulting to no materai payment. Please check the database", "Error");
                    }
                    long NetValue = Convert.ToInt64(Math.Round(temp));
                    NetCashFlow += NetValue;
                    GrossBuy += Convert.ToInt64(gbuy);
                    GrossSell += Convert.ToInt64(gsell);
                    string FormattedNetValue = NetValue < 0 ? $"({Math.Abs(NetValue):n0})" : $"{NetValue:n0}";
                    CustomerInfo customerData;
                    try
                    {
                        customerData = customerDataList.Find(a => a.CustomerCode == DailyReportList[i].CustomerCode)!;
                    }
                    catch
                    {
                        customerData = new();
                    }
                    string Rekening = "Bank Info Not Found!";
                    try
                    {
                        Rekening = NetValue < 0 ? FindRekening<CustomerInfo>(DailyReportList[i].CustomerCode) : $"{customerData.BankDetail.BankAccount}: {customerData.BankDetail.BankNumber} A/N: {customerData.BankDetail.BankName}";
                    }
                    catch
                    {
                        MessageBox.Show("Customer " + DailyReportList[i].CustomerCode + " not found!");
                    }
                    gfx.DrawString(DailyReportList[i].CustomerCode, font2, XBrushes.Black, new XRect(35, y, 30, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{(decimal)gbuy * (1 +FindFee<CustomerInfo>(DailyReportList[i].CustomerCode, true)):n0}", font2, XBrushes.Black, new XRect(65, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{(decimal)gsell * (1 - FindFee<CustomerInfo>(DailyReportList[i].CustomerCode, false)):n0}", font2, XBrushes.Black, new XRect(130, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{gbuy+gsell:n0}", font2, XBrushes.Black, new XRect(195, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString(FormattedNetValue, font2, XBrushes.Black, new XRect(260, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString(Rekening, font2, XBrushes.Black, new XRect(340, y, 197, 15), XStringFormats.CenterLeft);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 710) { DrawNewPageCustomer(i + 1); return; }
                }
            }

            void DrawGridBodyBrokerage(int j = 0)
            {
                CompanyData companyData = parseCompanyData();
                List<BrokerageInfo> brokerageDataList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
                DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
                Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                for (int i = j; i < DailyReportList.Count; i++)
                {
                    if (CompletedCode == DailyReportList[i].BrokerageCode) { continue; }
                    CompletedCode = DailyReportList[i].BrokerageCode;
                    double temp = 0;
                    long gbuy = 0;
                    long gsell = 0;
                    for (int k = i; k < DailyReportList.Count; k++)
                    {
                        if (DailyReportList[k].BrokerageCode != CompletedCode) { break; }
                        temp += DailyReportList[k].NetBrokerage;
                        gbuy += DailyReportList[k].GrossBuy;
                        gsell += DailyReportList[k].GrossSell;

                    }
                    long NetValue = Convert.ToInt64(Math.Round(temp));
                    if (settings.IncludeMateraiInCashflow)
                    {
                        if (settings.AlwaysApplyMaterai) NetValue += Consts.Materai;
                        else NetValue = addMaterai(gbuy + gsell, NetValue, CompletedCode);
                    }
                    NetCashFlow += NetValue;
                    string FormattedNetValue = NetValue < 0 ? $"({Math.Abs(NetValue):n0})" : $"{NetValue:n0}";
                    BrokerageInfo brokerageData;
                    try
                    {
                        brokerageData = brokerageDataList.Find(a => a.BrokerageCode == DailyReportList[i].BrokerageCode)!;
                        if (brokerageData is null) throw new NullReferenceException($"Brokerage Code ({DailyReportList[i].BrokerageCode}) not found! \r\nCreating temporary brokerage.");
                    }
                    catch (Exception ex)
                    {
                        brokerageData = new();
                        MessageBox.Show(ex.ToString(), "Error");
                    }

                    string Rekening = NetValue < 0 ? FindRekening<BrokerageInfo>(DailyReportList[i].BrokerageCode) : $"{brokerageData.BankDetail.BankAccount}: {brokerageData.BankDetail.BankNumber} A/N: {brokerageData.BankDetail.BankName}";
                    gfx.DrawString(DailyReportList[i].BrokerageCode, font2, XBrushes.Black, new XRect(35, y, 30, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{(decimal)gbuy * (1 + FindFee<BrokerageInfo>(DailyReportList[i].BrokerageCode, true)):n0}", font2, XBrushes.Black, new XRect(65, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{(decimal)gsell * (1 - FindFee<BrokerageInfo>(DailyReportList[i].BrokerageCode, false)):n0}", font2, XBrushes.Black, new XRect(130, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{gbuy + gsell:n0}", font2, XBrushes.Black, new XRect(195, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString(FormattedNetValue, font2, XBrushes.Black, new XRect(260, y, 65, 15), XStringFormats.CenterRight);
                    gfx.DrawString(Rekening, font2, XBrushes.Black, new XRect(340, y, 197, 15), XStringFormats.CenterLeft);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 710) { DrawNewPageBrokerage(i + 1); return; }
                }


                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(65, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"Gross Sell", font1, XBrushes.Black, new XRect(130, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"Total Gross", font1, XBrushes.Black, new XRect(195, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"Net Cashflow", font1, XBrushes.Black, new XRect(260, y, 65, 15), XStringFormats.CenterRight);
                y += 15;
                gfx.DrawString("Total", font1, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.Center);
                gfx.DrawString($"{GrossBuy:n0}", font2, XBrushes.Black, new XRect(65, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{GrossSell:n0}", font2, XBrushes.Black, new XRect(130, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{GrossBuy+GrossSell:n0}", font2, XBrushes.Black, new XRect(195, y, 65, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{NetCashFlow:n0}", font2, XBrushes.Black, new XRect(260, y, 65, 15), XStringFormats.CenterRight);
            }

            void DrawNewPageCustomer(int j)
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
                DrawSpecimen(document, gfx);
                DrawGridBodyCustomer(j);
            }

            void DrawNewPageBrokerage(int j)
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
                DrawSpecimen(document, gfx);
                DrawGridBodyBrokerage(j);
            }
        }

        private void DailyReportFrontCashflow()
        {
            DateTime[]? Dates = AskForDate($"Create Daily Report Front (Cashflow)");
            if (Dates == null) { return; }
            List<DailyReport> DailyReportList = ConvertJsonToObject<DailyReportCollection>(Paths.DailyReportFront + $"/{Dates[0].ToString("dd-MM-yyy")}.json").DailyReports;

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Front End", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Daily Report [Cashflow]", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);

            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 125, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {Dates[0].ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 125, 412, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 165, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {Dates[1].ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 165, 412, 40), XStringFormats.CenterLeft);

            int y = 210;
            long NetCashFlow = 0;
            string CompletedCode = "null";
            DrawGridHeader();
            DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ToList();
            //DrawGridBodyCustomer();
            DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
            DrawGridBodyBrokerage();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"\\Front-Cashflow-{Dates[0].ToString("dd-MMM-yyy")}", document);

            void DrawGridHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 50, 15), XStringFormats.Center);
                gfx.DrawString("Net Transaction", font1, XBrushes.Black, new XRect(75, y, 165, 15), XStringFormats.Center);
                gfx.DrawString("Bank Details", font1, XBrushes.Black, new XRect(250, y, 287, 15), XStringFormats.Center);
                y += 15;
            }

            /*void DrawGridBodyCustomer(int j = 0)
            {
                CompanyData companyData = parseCompanyData();
                List<CustomerInfo> customerDataList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ToList();
                for (int i = j; i < DailyReportList.Count; i++)
                {
                    if (CompletedCode == DailyReportList[i].CustomerCode) { continue; }
                    CompletedCode = DailyReportList[i].CustomerCode;
                    double temp = 0;
                    for (int k = i; k < DailyReportList.Count; k++)
                    {
                        if (DailyReportList[k].CustomerCode != CompletedCode) { break; }
                        temp += DailyReportList[k].NetCustomer;
                    }
                    long NetValue = Convert.ToInt64(Math.Round(temp));
                    NetCashFlow += NetValue;
                    string FormattedNetValue = NetValue < 0 ? $"({Math.Abs(NetValue):n0})" : $"{NetValue:n0}";
                    CustomerInfo customerData;
                    try
                    {
                        customerData = customerDataList.Find(a => a.CustomerCode == DailyReportList[i].CustomerCode)!;
                    }
                    catch
                    {
                        customerData = new();
                    }
                    string Rekening = NetValue < 0 ? FindRekening<CustomerInfo>(DailyReportList[i].CustomerCode) : $"{customerData.BankDetail.BankAccount}: {customerData.BankDetail.BankNumber} A/N: {customerData.BankDetail.BankName}";

                    gfx.DrawString(DailyReportList[i].CustomerCode, font2, XBrushes.Black, new XRect(35, y, 40, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(FormattedNetValue, font2, XBrushes.Black, new XRect(75, y, 165, 15), XStringFormats.CenterRight);
                    gfx.DrawString(Rekening, font2, XBrushes.Black, new XRect(250, y, 287, 15), XStringFormats.CenterLeft);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 710) { DrawNewPageCustomer(i + 1); return; }
                }
            }*/

            void DrawGridBodyBrokerage(int j = 0)
            {
                CompanyData companyData = parseCompanyData();
                List<BrokerageInfo> brokerageDataList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
                DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
                for (int i = j; i < DailyReportList.Count; i++)
                {
                    if (CompletedCode == DailyReportList[i].BrokerageCode) { continue; }
                    CompletedCode = DailyReportList[i].BrokerageCode;
                    double temp = 0;
                    long gross = 0;
                    for (int k = i; k < DailyReportList.Count; k++)
                    {
                        if (DailyReportList[k].BrokerageCode != CompletedCode) { break; }
                        temp += DailyReportList[k].NetBrokerage;
                        gross += DailyReportList[k].GrossBuy;
                        gross += DailyReportList[k].GrossSell;
                    }
                    long NetValue = Convert.ToInt64(Math.Round(temp));
                    //NetValue = addMaterai(gross, NetValue, CompletedCode);
                    NetCashFlow += NetValue;
                    string FormattedNetValue = NetValue < 0 ? $"({Math.Abs(NetValue):n0})" : $"{NetValue:n0}";
                    BrokerageInfo brokerageData;
                    try
                    {
                        brokerageData = brokerageDataList.Find(a => a.BrokerageCode == DailyReportList[i].BrokerageCode)!;
                    }
                    catch
                    {
                        brokerageData = new();
                    }
                    string Rekening = NetValue < 0 ? FindRekening<BrokerageInfo>(DailyReportList[i].BrokerageCode) : $"{brokerageData.BankDetail.BankAccount}: {brokerageData.BankDetail.BankNumber} A/N: {brokerageData.BankDetail.BankName}";

                    gfx.DrawString(DailyReportList[i].BrokerageCode, font2, XBrushes.Black, new XRect(35, y, 40, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(FormattedNetValue, font2, XBrushes.Black, new XRect(75, y, 165, 15), XStringFormats.CenterRight);
                    gfx.DrawString(Rekening, font2, XBrushes.Black, new XRect(250, y, 287, 15), XStringFormats.CenterLeft);
                    y += 15;
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    if (y > 710) { DrawNewPageBrokerage(i + 1); return; }
                }

                gfx.DrawString("Net Cashflow", font1, XBrushes.Black, new XRect(25, y, 50, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{NetCashFlow:n0}", font2, XBrushes.Black, new XRect(75, y, 165, 15), XStringFormats.CenterRight);
            }

            /*void DrawNewPageCustomer(int j)
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
                DrawSpecimen(document, gfx);
                DrawGridBodyCustomer(j);
            }*/

            void DrawNewPageBrokerage(int j)
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
                DrawSpecimen(document, gfx);
                DrawGridBodyBrokerage(j);
            }
        }

        static void ShowDailyReportData()
        {
            Process.Start(Environment.GetEnvironmentVariable("WINDIR") + @"\explorer.exe", Path.GetFullPath(Paths.DailyReport));
        }

        static string FindRekening<T>(string Identifier) where T : PersonelInfo
        {
            string path = Paths.CustomerData;
            if (typeof(T) == typeof(BrokerageInfo)) { path = Paths.BrokerageData; }
            List<T> PersonelData = ConvertJsonToObject<List<T>>(path);

            string attribute = "CustomerCode";
            if (typeof(T) == typeof(BrokerageInfo)) { attribute = "BrokerageCode"; }
            PropertyInfo propertyInfo = typeof(T).GetProperty(attribute)!;
            if (propertyInfo == null) { MessageBox.Show($"Invalid attribute: {attribute}"); return "N/A"; }

            for (int i = 0; i < PersonelData.Count; i++)
            {
                if (propertyInfo.GetValue(PersonelData[i]) as string == Identifier)
                {
                    return $"{PersonelData[i].RekeningBank}: {PersonelData[i].RekeningNumber} A/N: {PersonelData[i].RekeningName}";
                }
            }

            return "No bank details found";
        }

        static decimal FindFee<T>(string Identifier, bool isBuy) where T : PersonelInfo
        {
            string path = Paths.CustomerData;
            if (typeof(T) == typeof(BrokerageInfo)) { path = Paths.BrokerageData; }
            List<T> PersonelData = ConvertJsonToObject<List<T>>(path);

            string attribute = "CustomerCode";
            if (typeof(T) == typeof(BrokerageInfo)) { attribute = "BrokerageCode"; }
            PropertyInfo propertyInfo = typeof(T).GetProperty(attribute)!;
            if (propertyInfo == null) { MessageBox.Show($"Invalid attribute: {attribute}"); return 0; }

            for (int i = 0; i < PersonelData.Count; i++)
            {
                if (propertyInfo.GetValue(PersonelData[i]) as string == Identifier)
                {
                    decimal result = isBuy ? PersonelData[i].BuyFee / 100 : PersonelData[i].SellFee / 100;
                    return result;
                }
            }

            return 0;
        }
        
        //Undo methods

        static void UndoCustomerTracker()
        {
            DailyReportCollection DailyReports;
            if (AskUndoDate("Undo Daily Report (Balance Customer)") is DateTime transactionDate)
            {
                DailyReports = ConvertJsonToObject<DailyReportCollection>($"{Paths.DailyReportBack}/{transactionDate.ToString("dd-MM-yyyy")}.json");
            }
            else return;
            if (DailyReports == null) { MessageBox.Show("Error: No transactions found \n Please ensure you have chosen the right date"); return; }

            List<DailyReport> DailyReportList = DailyReports.DailyReports!;
            List<DailyReport> TempList = new();
            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BalanceTracker> TrackerList = ConvertJsonToObject<List<BalanceTracker>>(Paths.CustomerTracker);
            int index;
            long[] Transaction;

            //Add new entry if tracker does not exist
            for (int i = 0; i < CustomerList.Count; i++)
            {
                index = TrackerList.FindIndex(a => a.Code == CustomerList[i].CustomerCode);
                if (index < 0)
                {
                    BalanceTracker tracker = new()
                    {
                        Code = CustomerList[i].CustomerCode,
                        Balance = 0
                    };
                    TrackerList.Add(tracker);
                    continue;
                }
            }

            //Find total transaction for each customer
            DailyReportList = DailyReportList.OrderBy(a => a.CustomerCode).ToList();
            Transaction = new long[TrackerList.Count];
            HashSet<string> BrokerageHash;
            List<CustomerInfo> customerDataList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            for (int i = 0; i < TrackerList.Count; i++)
            {
                TempList = DailyReportList.FindAll(a => a.CustomerCode == TrackerList[i].Code).OrderBy(a => a.BrokerageCode).ToList();
                double temp = 0;
                long gross = 0;
                BrokerageHash = new();
                string currentBrokerage = "null ishfrdohaw9dq83";
                for (int j = 0; j < TempList.Count; j++)
                {
                    if (currentBrokerage != TempList[j].BrokerageCode)
                    {
                        gross = 0;
                        currentBrokerage = TempList[j].BrokerageCode;
                    }
                    //Negative because a netbuy would result in balance loss
                    temp -= TempList[j].NetCustomer;
                    gross += TempList[j].GrossSell;
                    gross += TempList[j].GrossBuy;
                    if (gross >= Consts.MinGrossForMaterai && TempList[j].BrokerageCode.Length < 5)
                    {
                        BrokerageHash.Add(TempList[j].BrokerageCode);
                    }
                }
                try
                {
                    temp -= customerDataList.Find(a => a.CustomerCode == TrackerList[i].Code)!.Materai ? Consts.Materai * BrokerageHash.Count : 0;
                }
                catch (Exception)
                {
                    MessageBox.Show($"Could not find matching customer data: {TrackerList[i].Code}. Defaulting to no materai payment. Please check the database", "Error");
                }
                Transaction[i] = Convert.ToInt64(Math.Round(temp));
                TrackerList[i].Balance -= Transaction[i];
            }

            WriteAsJson(Paths.CustomerTracker, TrackerList);
            MessageBox.Show("Undo Success");
        }

        static void UndoBrokerageTracker()
        {
            DailyReportCollection DailyReports;
            if (AskUndoDate("Undo Daily Report (Balance Brokerage)") is DateTime transactionDate)
            {
                DailyReports = ConvertJsonToObject<DailyReportCollection>($"{Paths.DailyReportBack}/{transactionDate.ToString("dd-MM-yyyy")}.json");
            }
            else return; 
            if (DailyReports == null) { MessageBox.Show("Error: No transactions found \n Please ensure you have chosen the right date"); return; }

            List<DailyReport> DailyReportList = DailyReports.DailyReports!;
            List<DailyReport> TempList = new();
            List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<BalanceTracker> TrackerList = ConvertJsonToObject<List<BalanceTracker>>(Paths.BrokerageTracker);
            int index;
            long[] Transaction;

            //Add new entry if tracker does not exist
            for (int i = 0; i < BrokerageList.Count; i++)
            {
                index = TrackerList.FindIndex(a => a.Code == BrokerageList[i].BrokerageCode);
                if (index < 0)
                {
                    BalanceTracker tracker = new()
                    {
                        Code = BrokerageList[i].BrokerageCode,
                        Balance = 0
                    };
                    TrackerList.Add(tracker);
                    continue;
                }
            }

            //Find total transaction for each broker
            DailyReportList = DailyReportList.OrderBy(a => a.BrokerageCode).ToList();
            Transaction = new long[TrackerList.Count];
            for (int i = 0; i < TrackerList.Count; i++)
            {
                TempList = DailyReportList.FindAll(a => a.BrokerageCode == TrackerList[i].Code);
                double temp = 0;
                long gross = 0;
                for (int j = 0; j < TempList.Count; j++)
                {
                    temp += TempList[j].NetBrokerage;
                    gross += TempList[j].GrossBuy;
                    gross += TempList[j].GrossSell;
                }
                Transaction[i] = Convert.ToInt64(Math.Round(temp));
                //Transaction[i] = addMaterai(gross, Transaction[i], TrackerList[i].Code!);
                TrackerList[i].Balance -= Transaction[i];
            }

            WriteAsJson(Paths.BrokerageTracker, TrackerList);
            MessageBox.Show("Undo Success");
        }

        static void UndoPersonelTracker()
        {
            DateTime? transactionDate = AskUndoDate($"Undo Daily Report (Balance Stock)");
            if (transactionDate == null) return;

            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            List<string> OtherCode = new();

            //Add Customer
            tradeData = tradeData.OrderBy(a => a.CustomerCode).ThenBy(a => a.Brokerage).ThenBy(a => a.ShareName).ToList();
            string CustomerCode = tradeData[0].CustomerCode;
            string BrokerageCode = tradeData[0].Brokerage;
            string ShareName = tradeData[0].ShareName;
            short isBuy = Convert.ToInt16(!tradeData[0].BS);
            short isSell = Convert.ToInt16(tradeData[0].BS);
            long QtyBuy = tradeData[0].Market == "Negosiasi" ? -tradeData[0].Qty * isBuy : -tradeData[0].Qty * isBuy * 100;
            long QtySell = tradeData[0].Market == "Negosiasi" ? -tradeData[0].Qty * isSell : -tradeData[0].Qty * isSell * 100;

            for (int i = 1; i < tradeData.Count; i++)
            {
                int isNego = tradeData[i].Market == "Negosiasi" ? 1 : 100;
                if (tradeData[i].CustomerCode != CustomerCode || tradeData[i].Brokerage != BrokerageCode || tradeData[i].ShareName != ShareName)
                {
                    compiledItemList.Add(new DailyReport()
                    {
                        CustomerCode = CustomerCode,
                        BrokerageCode = BrokerageCode,
                        ShareName = ShareName,
                        QtyBuy = QtyBuy,
                        QtySell = QtySell
                    });
                    CustomerCode = tradeData[i].CustomerCode;
                    BrokerageCode = tradeData[i].Brokerage;
                    ShareName = tradeData[i].ShareName;
                    isBuy = Convert.ToInt16(!tradeData[i].BS);
                    isSell = Convert.ToInt16(tradeData[i].BS);
                    QtyBuy = tradeData[i].Qty * isBuy * isNego;
                    QtySell = tradeData[i].Qty * isSell * isNego;
                    continue;
                }
                isBuy = Convert.ToInt16(!tradeData[i].BS);
                isSell = Convert.ToInt16(tradeData[i].BS);
                QtyBuy -= tradeData[i].Qty * isBuy * isNego;
                QtySell -= tradeData[i].Qty * isSell * isNego;
            }
            compiledItemList.Add(new DailyReport()
            {
                CustomerCode = CustomerCode,
                BrokerageCode = BrokerageCode,
                ShareName = ShareName,
                QtyBuy = QtyBuy,
                QtySell = QtySell
            });

            SavePersonelTracker(compiledItemList, OtherCode);
            MessageBox.Show("Undo Success");
        }

        static DateTime? AskUndoDate(string title)
        {
            Form form = new Form()
            {
                Text = title,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 150,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Undo Date";
            TransactionDateLabel.SetBounds(10, 10, 220, 20);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Today;
            TransactionDate.SetBounds(230, 10, 250, 20);

            System.Windows.Forms.Button Undo = new();
            Undo.Text = "Undo";
            Undo.DialogResult = DialogResult.OK;
            form.AcceptButton = Undo;
            Undo.SetBounds(200, 50, 110, 40);

            form.Controls.Add(TransactionDateLabel);
            form.Controls.Add(TransactionDate);
            form.Controls.Add(Undo);

            form.KeyDown += CloseWhenEscaped;

            if (form.ShowDialog() == DialogResult.OK)
            {
                return TransactionDate.Value;
            }
            else { return null; }
        }

        //Deposit and Withdraw Methods

        void ShowDepositCustomerPopup(bool isDeposit)
        {
            Form inputBox = new()
            {
                Text = "Deposit (Customer)",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 195,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                MaximizeBox = false
            };

            inputBox.KeyPreview = true;
            inputBox.KeyDown += BSForm_KeyDown;

            void BSForm_KeyDown(object? sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape)
                {
                    inputBox.Close();
                }
            }

            Label CodeLabel = new();
            CodeLabel.Text = "Customer Code:";
            CodeLabel.SetBounds(10, 10, 230, 20);

            ComboBox CustomerCode = new();
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.SetBounds(250, 10, 230, 20);

            Label DepositLabel = new();
            DepositLabel.Text = "Deposit:";
            DepositLabel.SetBounds(10, 40, 230, 20);

            TextBox Deposit = new();
            Deposit.TextChanged += UpdateLocaleString;
            Deposit.GotFocus += Text_SelectAll;
            Deposit.SetBounds(250, 40, 230, 20);

            System.Windows.Forms.Button button = new();
            button.Text = "OK";
            inputBox.AcceptButton = button;
            button.DialogResult = DialogResult.OK;
            button.BackColor = Color.White;
            button.ForeColor = Color.Black;
            button.SetBounds(200, 95, 110, 40);

            inputBox.Controls.Add(CodeLabel);
            inputBox.Controls.Add(CustomerCode);
            inputBox.Controls.Add(Deposit);
            inputBox.Controls.Add(DepositLabel);
            inputBox.Controls.Add(button);

            inputBox.AcceptButton = button;



            if (!isDeposit)
            {
                inputBox.Text = "Withdraw(Customer)";
                DepositLabel.Text = "Withdraw:";
            }

            DialogResult result = inputBox.ShowDialog();

            if (result == DialogResult.OK)
            {
                string sCode = Convert.ToString(CustomerCode.SelectedItem)!;
                List<BalanceTracker> CustomerTracker = ConvertJsonToObject<List<BalanceTracker>>(Paths.CustomerTracker);
                long bal = Deposit.Text == "" ? 0 : Convert.ToInt64(Deposit.Text!.Replace(",", ""));

                int index = CustomerTracker.FindIndex(a => a.Code == sCode);
                if (isDeposit) { CustomerTracker[index].Balance += bal; }
                else { CustomerTracker[index].Balance -= bal; }
                WriteAsJson(Paths.CustomerTracker, CustomerTracker);
            }
        }

        void ShowDepositBrokeragePopup(bool isDeposit)
        {
            Form inputBox = new()
            {
                Text = "Deposit (Broker)",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 195,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                MaximizeBox = false
            };

            inputBox.KeyPreview = true;
            inputBox.KeyDown += BSForm_KeyDown;

            void BSForm_KeyDown(object? sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape)
                {
                    inputBox.Close();
                }
            }

            Label CodeLabel = new();
            CodeLabel.Text = "Brokerage Code:";
            CodeLabel.SetBounds(10, 10, 230, 20);

            ComboBox BrokerageCode = new();
            BrokerageCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> BrokerageCodeList = new();
            try
            {
                for (int i = 0; i < BrokerageInfoList.Count; i++) { BrokerageCodeList.Add(BrokerageInfoList[i].BrokerageCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }
            BrokerageCode.DataSource = BrokerageCodeList;
            BrokerageCode.SetBounds(250, 10, 230, 20);

            Label DepositLabel = new();
            DepositLabel.Text = "Deposit:";
            DepositLabel.SetBounds(10, 40, 230, 20);

            TextBox Deposit = new();
            Deposit.TextChanged += UpdateLocaleString;
            Deposit.GotFocus += Text_SelectAll;
            Deposit.SetBounds(250, 40, 230, 20);

            System.Windows.Forms.Button button = new();
            button.Text = "OK";
            inputBox.AcceptButton = button;
            button.DialogResult = DialogResult.OK;
            button.BackColor = Color.White;
            button.ForeColor = Color.Black;
            button.SetBounds(200, 95, 110, 40);

            inputBox.Controls.Add(CodeLabel);
            inputBox.Controls.Add(BrokerageCode);
            inputBox.Controls.Add(Deposit);
            inputBox.Controls.Add(DepositLabel);
            inputBox.Controls.Add(button);

            inputBox.AcceptButton = button;



            if (!isDeposit)
            {
                inputBox.Text = "Withdraw (Brokerage)";
                DepositLabel.Text = "Withdraw:";
            }

            DialogResult result = inputBox.ShowDialog();

            if (result == DialogResult.OK)
            {
                string sCode = Convert.ToString(BrokerageCode.SelectedItem)!;
                List<BalanceTracker> BrokerageTrackerList = ConvertJsonToObject<List<BalanceTracker>>(Paths.BrokerageTracker);
                long bal = Deposit.Text == "" ? 0 : Convert.ToInt64(Deposit.Text!.Replace(",", ""));

                int index = BrokerageTrackerList.FindIndex(a => a.Code == sCode);
                if (isDeposit) { BrokerageTrackerList[index].Balance += bal; }
                else { BrokerageTrackerList[index].Balance -= bal; }
                WriteAsJson(Paths.BrokerageTracker, BrokerageTrackerList);
            }
        }


        //Methods for monthly compile

        void ShowMonthlyCompileForm()
        {
            Form MonthlyForm = new()
            {
                Text = "Create Monthly Report (I & C)",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 220,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                MaximizeBox = false
            };

            Label CompileTypeLabel = new();
            CompileTypeLabel.Text = "Compile to:";
            CompileTypeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox CompileType = new();
            string[] Source = { "Front End - Rebate Client", "Front End - Reward", "Back End - Rebate Client", "Back End - Rebate Brokerage", "Back End - Cashflow" };
            CompileType.DataSource = Source;
            CompileType.DropDownStyle = ComboBoxStyle.DropDownList;
            CompileType.SetBounds(250, 10, 230, 20);

            Label PeriodStartLabel = new();
            PeriodStartLabel.Text = "Period start:";
            PeriodStartLabel.SetBounds(10, 40, 230, 20);

            DateTime Today = DateTime.Today;
            DateTimePicker PeriodStart = new();
            PeriodStart.Value = Today.Date.AddDays(1 - Today.Day);
            PeriodStart.SetBounds(250, 40, 230, 20);

            Label PeriodEndLabel = new();
            PeriodEndLabel.Text = "Period end:";
            PeriodEndLabel.SetBounds(10, 70, 230, 20);

            DateTimePicker PeriodEnd = new();
            PeriodEnd.Value = new DateTime(Today.Year, Today.Month, DateTime.DaysInMonth(Today.Year, Today.Month));
            PeriodEnd.SetBounds(250, 70, 230, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Compile";
            MonthlyForm.AcceptButton = Compile;
            Compile.DialogResult = DialogResult.OK;
            Compile.SetBounds(200, 110, 110, 40);

            MonthlyForm.Controls.Add(CompileTypeLabel);
            MonthlyForm.Controls.Add(CompileType);
            MonthlyForm.Controls.Add(PeriodStartLabel);
            MonthlyForm.Controls.Add(PeriodStart);
            MonthlyForm.Controls.Add(PeriodEndLabel);
            MonthlyForm.Controls.Add(PeriodEnd);
            MonthlyForm.Controls.Add(Compile);

            MonthlyForm.KeyDown += CloseWhenEscaped;

            if (MonthlyForm.ShowDialog() == DialogResult.OK)
            {
                Action<DateTime, DateTime>[] Actions = { CreateFrontRebateClientPDF, CreateFrontRewardPDF, CreateBackRebateClientPDF, CreateBackRebateBrokeragePDF, CreateBackCashflowPDF };
                Actions[CompileType.SelectedIndex](PeriodStart.Value, PeriodEnd.Value);
            }
        }

        private void CreateFrontRebateClientPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = FilterByDate(PeriodStart, PeriodEnd, Paths.DailyReportFront);
            if (DailyReportPaths[0] == "") { return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportFront}/{PeriodStart.ToString("dd-MMM-yyy")}-Front.json");
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Front End (C2)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Summary (Client Rebate)", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 105, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 105, 487, 40), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 145, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 145, 487, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReport> CompiledReports = new();
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    int index = CompiledReports.FindIndex(a => a.BrokerageCode == DailyReports[j].BrokerageCode);
                    if (index == -1)
                    {
                        CompiledReports.Add(DailyReports[j]);
                    }
                    else
                    {
                        CompiledReports[index].GrossBuy += DailyReports[j].GrossBuy;
                        CompiledReports[index].GrossSell += DailyReports[j].GrossSell;
                    }
                }
            }
            long TotalGrossBuy = 0;
            long TotalGrossSell = 0;
            long TotalRebate = 0;
            DrawGridBody();
            DrawTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-Front (Rebate)", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Brokerage Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Rebate", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    long rebate = FindRebate(CompiledReports[i].BrokerageCode, false);
                    if (rebate == -1) { continue; }
                    long ThisRebate = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * rebate);
                    TotalGrossBuy += CompiledReports[i].GrossBuy;
                    TotalGrossSell += CompiledReports[i].GrossSell;
                    TotalRebate += ThisRebate;
                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].BrokerageCode, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{ThisRebate:n0}", font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Total", font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalGrossBuy:n0}", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossBuy + TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private void CreateFrontRewardPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = FilterByDate(PeriodStart, PeriodEnd, Paths.DailyReportFront);
            if (DailyReportPaths[0] == "") { return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportFront}/{PeriodStart.ToString("dd-MMM-yyy")}-Front.json");
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Front End (C3)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Summary (Reward)", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 105, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 105, 487, 40), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 145, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 145, 487, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReport> CompiledReports = new();
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    int index = CompiledReports.FindIndex(a => a.BrokerageCode == DailyReports[j].BrokerageCode);
                    if (index == -1)
                    {
                        CompiledReports.Add(DailyReports[j]);
                    }
                    else
                    {
                        CompiledReports[index].GrossBuy += DailyReports[j].GrossBuy;
                        CompiledReports[index].GrossSell += DailyReports[j].GrossSell;
                    }
                }
            }
            long TotalRebate = 0;
            DrawGridBody();
            DrawTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-Front (Reward)", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Account Name", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Reward", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                int reward;
                long ThisReward;
                string accName;
                List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    reward = 0;
                    accName = "Not Found";
                    int index = BrokerageList.FindIndex(a => a.BrokerageCode == CompiledReports[i].BrokerageCode);
                    if (index >= 0) { reward = BrokerageList[index].Reward; accName = BrokerageList[index].AccountName!; }
                    ThisReward = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * reward);
                    TotalRebate += ThisReward;
                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(accName, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{ThisReward:n0}", font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Total", font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private void CreateBackRebateClientPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = FilterByDate(PeriodStart, PeriodEnd, Paths.DailyReportBack);
            if (DailyReportPaths[0] == "") { return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Back End (C1)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Summary (Client Rebate)", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 105, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 105, 487, 40), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 145, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 145, 487, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReport> CompiledReports = new();
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    int index = CompiledReports.FindIndex(a => a.CustomerCode == DailyReports[j].CustomerCode);
                    if (index == -1)
                    {
                        CompiledReports.Add(new DailyReport()
                        {
                            CustomerCode = DailyReports[j].CustomerCode,
                            GrossBuy = DailyReports[j].GrossBuy,
                            GrossSell = DailyReports[j].GrossSell
                        });
                    }
                    else
                    {
                        CompiledReports[index].GrossBuy += DailyReports[j].GrossBuy;
                        CompiledReports[index].GrossSell += DailyReports[j].GrossSell;
                    }
                }
            }
            long TotalGrossBuy = 0;
            long TotalGrossSell = 0;
            long TotalRebate = 0;
            DrawGridBody();
            DrawTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-Back (Rebate Client)", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Customer Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Rebate", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                long rebate;
                long ThisRebate;
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    rebate = FindRebate(CompiledReports[i].CustomerCode, true);
                    if (rebate == -1) { continue; }
                    ThisRebate = (CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) * rebate / 1000000000;
                    TotalGrossBuy += CompiledReports[i].GrossBuy;
                    TotalGrossSell += CompiledReports[i].GrossSell;
                    TotalRebate += ThisRebate;
                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].CustomerCode, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{ThisRebate:n0}", font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Total", font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalGrossBuy:n0}", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossBuy + TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private void CreateBackRebateBrokeragePDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = FilterByDate(PeriodStart, PeriodEnd, Paths.DailyReportBack);
            if (DailyReportPaths[0] == "") { return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Back End (I2)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Summary (Brokerage Rebate)", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 105, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 105, 487, 40), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 145, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 145, 487, 40), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReport> CompiledReports = new();
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    int index = CompiledReports.FindIndex(a => a.BrokerageCode == DailyReports[j].BrokerageCode);
                    if (index == -1)
                    {
                        CompiledReports.Add(new DailyReport()
                        {
                            BrokerageCode = DailyReports[j].BrokerageCode,
                            GrossBuy = DailyReports[j].GrossBuy,
                            GrossSell = DailyReports[j].GrossSell
                        });
                    }
                    else
                    {
                        CompiledReports[index].GrossBuy += DailyReports[j].GrossBuy;
                        CompiledReports[index].GrossSell += DailyReports[j].GrossSell;
                    }
                }
            }
            long TotalGrossBuy = 0;
            long TotalGrossSell = 0;
            long TotalRebate = 0;
            DrawGridBody();
            DrawTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-Back (Rebate Brokerage)", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Brokerage Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Rebate", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                long rebate;
                long ThisRebate;
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    rebate = FindRebate(CompiledReports[i].BrokerageCode, false);
                    if (rebate == -1) { continue; }
                    ThisRebate = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * rebate);
                    TotalGrossBuy += CompiledReports[i].GrossBuy;
                    TotalGrossSell += CompiledReports[i].GrossSell;
                    TotalRebate += ThisRebate;
                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].BrokerageCode, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{ThisRebate:n0}", font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Total", font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalGrossBuy:n0}", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGrossBuy + TotalGrossSell:n0}", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private void CreateBackCashflowPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = FilterByDate(PeriodStart, PeriodEnd, Paths.DailyReportBack);
            if (DailyReportPaths[0] == "") { return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Back End (I1)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Transaction Summary (Cashflow)", font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 105, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 105, 487, 40), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 145, 75, 40), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(100, 145, 487, 40), XStringFormats.CenterLeft);

            int y = 185;
            long SubTotal = 0;
            long GrandTotal = 0;

            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                if (y > 710) { NewPage(); }
                gfx.DrawString($"Transaction Date: {dailyReportCollections[i].TransactionDate.ToString("dd MMM yyy")}", font1, XBrushes.Black, new XRect(25, y, 562, 15), XStringFormats.CenterLeft);
                y += 15;
                DrawGridHeader();
                DrawGridBodyCustomer(i);
                DrawGridBodyBrokerage(i);
                DrawSubTotal(i);
                y += 15;
            }
            DrawGrandTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-Back (Cashflow)", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Code", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Net Transaction", font1, XBrushes.Black, new XRect(100, y, 487, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBodyCustomer(int i)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                DailyReports = DailyReports.OrderBy(a => a.CustomerCode).ThenBy(a => a.BrokerageCode).ToList();
                string CheckedCustomer = "null";
                List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                HashSet<string> BrokerageHash;
                Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    if (DailyReports[j].CustomerCode == CheckedCustomer) { continue; }
                    CheckedCustomer = DailyReports[j].CustomerCode;
                    double temp = 0; 
                    long gross = 0;
                    string currentBrokerage = "null ishfrdohaw9dq83";
                    BrokerageHash = new();
                    for (int k = j; k < DailyReports.Count; k++)
                    {
                        if (DailyReports[k].CustomerCode != CheckedCustomer) { break; }
                        if (currentBrokerage != DailyReports[k].BrokerageCode)
                        {
                            gross = 0;
                            currentBrokerage = DailyReports[k].BrokerageCode;
                        }
                        temp += DailyReports[k].NetCustomer;
                        gross += DailyReports[k].GrossSell;
                        gross += DailyReports[k].GrossBuy;
                        if ((gross >= Consts.MinGrossForMaterai || settings.AlwaysApplyMaterai) && DailyReports[k].BrokerageCode.Length < 5)
                        {
                            BrokerageHash.Add(DailyReports[k].BrokerageCode);
                        }

                    }
                    try
                    {
                        temp += CustomerList.Find(a => a.CustomerCode == CheckedCustomer)!.Materai && settings.IncludeMateraiInCashflow ? Consts.Materai * BrokerageHash.Count : 0;
                    }
                    catch (Exception)
                    {
                        MessageBox.Show($"Could not find matching customer data: {CheckedCustomer}. Defaulting to no materai payment. Please check the database", "Error");
                    }
                    long NetTransaction = Convert.ToInt64(Math.Round(temp));
                    string NetTransactionAsString = NetTransaction < 0 ? $"({Math.Abs(NetTransaction):n0})" : $"{NetTransaction:n0}";
                    if (y > 690) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(DailyReports[j].CustomerCode, font2, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(NetTransactionAsString, font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
                    SubTotal += NetTransaction;
                    y += 15;
                }
            }

            void DrawGridBodyBrokerage(int i)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                DailyReports = DailyReports.OrderBy(a => a.BrokerageCode).ToList();
                string CheckedBrokerage = "null";
                Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    if (CheckedBrokerage == DailyReports[j].BrokerageCode) { continue; }
                    CheckedBrokerage = DailyReports[j].BrokerageCode;
                    double temp = 0;
                    long gross = 0;
                    for (int k = j; k < DailyReports.Count; k++)
                    {
                        if (DailyReports[k].BrokerageCode != CheckedBrokerage) { break; }
                        temp += DailyReports[k].NetBrokerage;
                        gross += DailyReports[k].GrossBuy;
                        gross += DailyReports[k].GrossSell;
                    }
                    long NetTransaction = Convert.ToInt64(Math.Round(temp));
                    if (settings.IncludeMateraiInCashflow)
                    {
                        if (settings.AlwaysApplyMaterai) NetTransaction += Consts.Materai;
                        else NetTransaction = addMaterai(gross, NetTransaction, CheckedBrokerage);
                    }
                    string NetTransactionAsString = NetTransaction < 0 ? $"({Math.Abs(NetTransaction):n0})" : $"{NetTransaction:n0}";
                    if (y > 690) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(DailyReports[j].BrokerageCode, font2, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(NetTransactionAsString, font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
                    SubTotal += NetTransaction;
                    y += 15;
                }
            }

            void DrawSubTotal(int i)
            {
                if (y > 710) { NewPage(); }
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Subtotal", font1, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{SubTotal:n0}", font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
                GrandTotal += SubTotal;
                SubTotal = 0;
                y += 15;
            }

            void DrawGrandTotal()
            {
                if (y > 710) { NewPage(); }
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Grand Total", font2, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{GrandTotal:n0}", font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private static string[] FilterByDate(DateTime start, DateTime end, string path)
        {
            if (DateTime.Compare(start, end) > 0) { MessageBox.Show("Start date cannot be set after the end date"); return new string[] { "" }; }
            List<string> tempOut = new();
            string[] DailyReportPaths;
            DailyReportCollection temp;
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(path)); }
            catch { MessageBox.Show("Data not found"); return new string[] { "" }; }
            for (int i = 0; i < DailyReportPaths.Length; i++)
            {
                temp = ConvertJsonToObject<DailyReportCollection>(DailyReportPaths[i]);
                if (DateTime.Compare(start, temp.TransactionDate) <= 0 && DateTime.Compare(end, temp.TransactionDate) >= 0) { tempOut.Add(DailyReportPaths[i]); }
            }

            if (tempOut.Count < 1) { MessageBox.Show("No data found between these dates"); return new string[] { "" }; }
            string[] output = new string[tempOut.Count];
            for (int i = 0; i < tempOut.Count; i++)
            {
                output[i] = tempOut[i];
            }

            return output;
        }

        private static MonthlyReport CreateMonthlyReport(string[] DailyReportPaths, DateTime PeriodStart, DateTime PeriodEnd, string path)
        {
            List<DailyReportCollection> DailyReports = new();
            for (int i = 0; i < DailyReportPaths.Length; i++)
            {
                DailyReports.Add(ConvertJsonToObject<DailyReportCollection>(DailyReportPaths[i]));
            }
            MonthlyReport monthlyReport = new()
            {
                PeriodStart = PeriodStart,
                PeriodEnd = PeriodEnd,
                DailyReportCollections = DailyReports
            };
            WriteAsJson(path, monthlyReport);
            return monthlyReport;
        }

        static int FindRebate(string Identifier, bool CustomerOrBrokerage)
        {
            string path = CustomerOrBrokerage ? Paths.CustomerData : Paths.BrokerageData;
            var PersonelData = CustomerOrBrokerage ? ConvertJsonToObject<List<CustomerInfo>>(path) : ConvertJsonToObject<List<BrokerageInfo>>(path);

            string attribute = CustomerOrBrokerage ? "CustomerCode" : "BrokerageCode";
            PropertyInfo? propertyInfo = CustomerOrBrokerage ? typeof(CustomerInfo).GetProperty(attribute) : typeof(BrokerageInfo).GetProperty(attribute);
            if (propertyInfo == null) { MessageBox.Show($"Invalid attribute: {attribute}"); return 0; }

            for (int i = 0; i < PersonelData.Count; i++)
            {
                if (propertyInfo.GetValue(PersonelData[i]) as string == Identifier)
                {
                    int result = PersonelData[i].Rebate;
                    return result;
                }
            }

            return -1;
        }

        //Trading Summary Personel

        private void TradingSummary()
        {
            Form SummaryForm = new()
            {
                Text = "Create Transaction Summary (Report)",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 235,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                MaximizeBox = false
            };

            Label SummaryTypeLabel = new();
            SummaryTypeLabel.Text = "Compile to:";
            SummaryTypeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox SummaryType = new();
            string[] Source = { "Front End", "Back End" };
            SummaryType.DataSource = Source;
            SummaryType.DropDownStyle = ComboBoxStyle.DropDownList;
            SummaryType.SetBounds(250, 10, 230, 20);

            Label CodeLabel = new();
            CodeLabel.Text = "Code:";
            CodeLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.ComboBox Code = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> PersonelList = new();
            try
            {
                for (int i = 0; i < BrokerageInfoList.Count; i++) { PersonelList.Add(BrokerageInfoList[i].BrokerageCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("Data Not Found");
            }
            Code.DataSource = PersonelList;
            Code.DropDownStyle = ComboBoxStyle.DropDownList;
            Code.SetBounds(250, 40, 230, 20);

            Label PeriodStartLabel = new();
            PeriodStartLabel.Text = "Period start:";
            PeriodStartLabel.SetBounds(10, 70, 230, 20);

            DateTimePicker PeriodStart = new();
            DateTime Today = DateTime.Today;
            PeriodStart.Value = new DateTime(Today.Year, Today.Month, 1);
            PeriodStart.SetBounds(250, 70, 230, 20);

            Label PeriodEndLabel = new();
            PeriodEndLabel.Text = "Period end:";
            PeriodEndLabel.SetBounds(10, 100, 230, 20);

            DateTimePicker PeriodEnd = new();
            PeriodEnd.Value = new DateTime(Today.Year, Today.Month, DateTime.DaysInMonth(Today.Year, Today.Month));
            PeriodEnd.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Compile";
            SummaryForm.AcceptButton = Compile;
            Compile.DialogResult = DialogResult.OK;
            Compile.SetBounds(200, 140, 110, 40);

            SummaryForm.Controls.Add(SummaryTypeLabel);
            SummaryForm.Controls.Add(SummaryType);
            SummaryForm.Controls.Add(CodeLabel);
            SummaryForm.Controls.Add(Code);
            SummaryForm.Controls.Add(PeriodStartLabel);
            SummaryForm.Controls.Add(PeriodStart);
            SummaryForm.Controls.Add(PeriodEndLabel);
            SummaryForm.Controls.Add(PeriodEnd);
            SummaryForm.Controls.Add(Compile);

            SummaryType.SelectedIndexChanged += (s, e) =>
            {
                PersonelList.Clear();
                if (SummaryType.SelectedIndex == 0)
                {
                    for (int i = 0; i < BrokerageInfoList.Count; i++) { PersonelList.Add(BrokerageInfoList[i].BrokerageCode!); }
                }
                else
                {
                    for (int i = 0; i < CustomerInfoList.Count; i++) { PersonelList.Add(CustomerInfoList[i].CustomerCode!); }
                }
                Code.DataSource = null;
                Code.DataSource = PersonelList;
            };

            SummaryForm.KeyDown += CloseWhenEscaped;

            if (SummaryForm.ShowDialog() == DialogResult.OK)
            {
                Action<string, DateTime, DateTime, MonthlyReport?>[] Actions = { CreateFrontSummaryPDF, CreateBackSummaryPDF };
                Actions[SummaryType.SelectedIndex](Code.SelectedItem.ToString()!, PeriodStart.Value, PeriodEnd.Value, null);
            }
        }

        private void CreateFrontSummaryPDF(string Identifier, DateTime PeriodStart, DateTime PeriodEnd, MonthlyReport? monthlyReport = null)
        {
            if (monthlyReport == null)
            {
                string path = SelectFile(Paths.MonthlyReportFront, "Json Files (*json) | *json");
                if (path == "") { return; }
                monthlyReport = ConvertJsonToObject<MonthlyReport>(path);
            }
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;
            List<BrokerageInfo> BrokerageList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 20, XFontStyle.Bold);

            string accName = "Not Found";
            for (int i = 0; i < BrokerageList.Count; i++) { if (BrokerageList[i].BrokerageCode == Identifier) { accName = BrokerageList[i].AccountName!; break; }; }

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Front End (R2)", font3, XBrushes.Black, new XRect(25, 25, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Trading Summary Client", font3, XBrushes.Black, new XRect(25, 50, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Brokerage Code", font3, XBrushes.Black, new XRect(25, 75, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + Identifier, font3, XBrushes.Black, new XRect(200 , 75, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Account Name", font3, XBrushes.Black, new XRect(25, 100, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + accName, font3, XBrushes.Black, new XRect(200, 100, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 125, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(200, 125, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 150, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(200, 150, 387, 25), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReportCollection> CompiledReports = new();
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                DailyReports = DailyReports.OrderBy(a => a.BrokerageCode).ToList();
                int index = DailyReports.FindIndex(a => a.BrokerageCode == Identifier);
                if (index == -1) { continue; }
                List<DailyReport> TempDaily = new() { new DailyReport() { QtyBuy = 0, QtySell = 0 } };
                for (int j = index; j < DailyReports.Count; j++)
                {
                    if (DailyReports[j].BrokerageCode != Identifier) { break; }
                    TempDaily[0].GrossBuy += DailyReports[j].GrossBuy;
                    TempDaily[0].GrossSell += DailyReports[j].GrossSell;
                    TempDaily[0].NetBrokerage += DailyReports[j].NetBrokerage;
                }
                if (TempDaily.Count < 1) { continue; }
                DailyReportCollection TempCollection = new()
                {
                    TransactionDate = dailyReportCollections[i].TransactionDate,
                    DueDate = dailyReportCollections[i].DueDate,
                    DailyReports = TempDaily
                };
                CompiledReports.Add(TempCollection);
            }
            long TotalBuy = 0;
            long TotalSell = 0;
            long TotalGross = 0;
            long TotalNet = 0;
            DrawGridBody();
            DrawTotal();

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-{Identifier}-Front", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Trx Date", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Net Transaction", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                long TempGross;
                long TempNet;
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    decimal BuyFee = FindFee<BrokerageInfo>(Identifier, true);
                    decimal SellFee = FindFee<BrokerageInfo>(Identifier, false);
                    TotalBuy += CompiledReports[i].DailyReports![0].GrossBuy;
                    TotalSell += CompiledReports[i].DailyReports![0].GrossSell;
                    TempGross = CompiledReports[i].DailyReports![0].GrossBuy + CompiledReports[i].DailyReports![0].GrossSell;
                    TempNet = Convert.ToInt64(Math.Round(CompiledReports[i].DailyReports![0].NetBrokerage));
                    TotalGross += TempGross;
                    TotalNet += TempNet;
                    string NetAsString = TempNet < 0 ? $"({Math.Abs(TempNet):n0})" : $"{TempNet:n0}";

                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].TransactionDate.ToString("dd/MM/yy"), font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].DailyReports![0].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].DailyReports![0].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{TempGross:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString(NetAsString, font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                string NetAsString = TotalNet < 0 ? $"({Math.Abs(TotalNet):n0})" : $"{TotalNet:n0}";
                gfx.DrawString("Total", font1, XBrushes.Black, new XRect(25, y, 50, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGross:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString(NetAsString, font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        private void CreateBackSummaryPDF(string Identifier, DateTime PeriodStart, DateTime PeriodEnd, MonthlyReport? monthlyReport = null)
        {
            if (monthlyReport == null)
            {
                string path = SelectFile(Paths.MonthlyReportBack, "Json Files (*json) | *json");
                if (path == "") { return; }
                monthlyReport = ConvertJsonToObject<MonthlyReport>(path);
            }
            List<DailyReportCollection> dailyReportCollections = monthlyReport.DailyReportCollections!;
            List<CustomerInfo> CustomerList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            //Default size if 612 x 729 (Letter Paper)
            PdfDocument pdf = new PdfDocument();
            PdfPage page = pdf.AddPage();
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 20, XFontStyle.Bold);

            string accName = "Not Found";
            for (int i = 0; i < CustomerList.Count; i++) { if (CustomerList[i].CustomerCode == Identifier) { accName = CustomerList[i].CustomerName!; break; }; }

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);

            DrawSpecimen(pdf, gfx);

            gfx.DrawString("Back End (R1)", font3, XBrushes.Black, new XRect(25, 25, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Trading Summary Client", font3, XBrushes.Black, new XRect(25, 50, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Customer Code", font3, XBrushes.Black, new XRect(25, 75, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + Identifier, font3, XBrushes.Black, new XRect(200, 75, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Customer Name", font3, XBrushes.Black, new XRect(25, 100, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + accName, font3, XBrushes.Black, new XRect(200, 100, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("From", font3, XBrushes.Black, new XRect(25, 125, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodStart.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(200, 125, 387, 25), XStringFormats.CenterLeft);
            gfx.DrawString("To", font3, XBrushes.Black, new XRect(25, 150, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + PeriodEnd.ToString("dd MMMM yyy"), font3, XBrushes.Black, new XRect(200, 150, 387, 25), XStringFormats.CenterLeft);

            int y = 185;
            DrawGridHeader();
            List<DailyReportCollection> CompiledReports = new();
            List<CustomerInfo> customerDataList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            HashSet<string> BrokerageHash;
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                DailyReports = DailyReports.OrderBy(a => a.CustomerCode).ThenBy(a => a.BrokerageCode).ToList();
                int index = DailyReports.FindIndex(a => a.CustomerCode == Identifier);
                if (index == -1) { continue; }
                long gross = 0;
                string currentBrokerage = "null ishfrdohaw9dq83";
                BrokerageHash = new();
                List<DailyReport> TempDaily = new() { new DailyReport() { QtyBuy = 0, QtySell = 0 } };
                for (int j = index; j < DailyReports.Count; j++)
                {
                    if (DailyReports[j].CustomerCode != Identifier) { break; }
                    if (currentBrokerage != DailyReports[j].BrokerageCode)
                    {
                        gross = 0;
                        currentBrokerage = DailyReports[j].BrokerageCode;
                    }
                    TempDaily[0].GrossBuy += DailyReports[j].GrossBuy;
                    TempDaily[0].GrossSell += DailyReports[j].GrossSell;
                    TempDaily[0].NetCustomer += DailyReports[j].NetCustomer;
                    gross += DailyReports[j].GrossBuy + DailyReports[j].GrossSell;
                    if ((gross >= Consts.MinGrossForMaterai || settings.AlwaysApplyMaterai) && DailyReports[j].BrokerageCode.Length < 5)
                    {
                        BrokerageHash.Add(DailyReports[j].BrokerageCode);
                    }
                }
                if (TempDaily.Count < 1) { continue; }
                try
                {
                    TempDaily[0].NetCustomer += customerDataList.Find(a => a.CustomerCode == Identifier)!.Materai && settings.IncludeMateraiInCashflow  ? Consts.Materai * BrokerageHash.Count : 0;
                }
                catch (Exception)
                {
                    MessageBox.Show($"Could not find matching customer data: {Identifier}. Defaulting to no materai payment. Please check the database", "Error");
                }
                DailyReportCollection TempCollection = new()
                {
                    TransactionDate = dailyReportCollections[i].TransactionDate,
                    DueDate = dailyReportCollections[i].DueDate,
                    DailyReports = TempDaily
                };
                CompiledReports.Add(TempCollection);
            }
            long TotalBuy = 0;
            long TotalSell = 0;
            long TotalGross = 0;
            double TotalNet = 0;
            DrawGridBody();
            DrawTotal();

            SaveAndOpenPDF(settings.PdfPath + "/MonthlyReport", $"{PeriodStart.ToString("dd-MMM-yyy")}-{Identifier}-Back", pdf);

            void DrawGridHeader()
            {
                gfx.DrawString("Trx Date", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.Center);
                gfx.DrawString("Gross Buy", font1, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Sell", font1, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Gross Transaction", font1, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.Center);
                gfx.DrawString("Net Transaction", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.Center);
                y += 15;
            }

            void DrawGridBody()
            {
                long TempGross;
                double TempNet;
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    TempGross = CompiledReports[i].DailyReports![0].GrossBuy + CompiledReports[i].DailyReports![0].GrossSell;
                    TempNet = CompiledReports[i].DailyReports![0].NetCustomer;

                    TotalBuy += CompiledReports[i].DailyReports![0].GrossBuy;
                    TotalSell += CompiledReports[i].DailyReports![0].GrossSell;
                    TotalGross += TempGross;
                    TotalNet += TempNet;
                    string NetAsString = TempNet < 0 ? $"({Math.Abs(Math.Round(TempNet)):n0})" : $"{Math.Round(TempNet):n0}";

                    if (y > 710) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].TransactionDate.ToString("dd/MM/yy"), font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{CompiledReports[i].DailyReports![0].GrossBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{CompiledReports[i].DailyReports![0].GrossSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{TempGross:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString(NetAsString, font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                string NetAsString = TotalNet < 0 ? $"({Math.Abs(Math.Round(TotalNet)):n0})" : $"{Math.Round(TotalNet):n0}";
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Total", font1, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{TotalBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString($"{TotalGross:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                gfx.DrawString(NetAsString, font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(pdf, gfx);
                y = 25;
            }
        }

        //Custom PDFs

        private DateAndShare? ShowCustomReportForm(string title)
        {
            Form form = new Form()
            {
                Text = title,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 240,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Transaction Date";
            TransactionDateLabel.SetBounds(10, 10, 220, 20);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Today;
            TransactionDate.SetBounds(230, 10, 250, 20);

            Label DueDateLabel = new();
            DueDateLabel.Text = "Due Date";
            DueDateLabel.SetBounds(10, 40, 220, 20);

            DateTimePicker DueDate = new();
            DueDate.Value = DateTime.Today.AddDays(2);
            if (DueDate.Value.DayOfWeek == DayOfWeek.Saturday || DueDate.Value.DayOfWeek == DayOfWeek.Sunday) { DueDate.Value = DueDate.Value.AddDays(2); }
            DueDate.SetBounds(230, 40, 250, 20);

            Label CodeLabel = new();
            CodeLabel.Text = "Customer Code:";
            CodeLabel.SetBounds(10, 70, 220, 20);

            ComboBox CustomerCode = new();
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.SetBounds(230, 70, 250, 20);

            Label DepositLabel = new();
            DepositLabel.Text = "Deposit/Withdraw";
            DepositLabel.SetBounds(10, 100, 220, 20);

            TextBox Deposit = new();
            Deposit.GotFocus += Text_SelectAll;
            Deposit.TextChanged += UpdateLocaleString;
            Deposit.SetBounds(230, 100, 250, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Compile";
            Compile.DialogResult = DialogResult.OK;
            form.AcceptButton = Compile;
            Compile.SetBounds(200, 140, 110, 40);

            form.Controls.Add(TransactionDateLabel);
            form.Controls.Add(TransactionDate);
            form.Controls.Add(DueDateLabel);
            form.Controls.Add(DueDate);
            form.Controls.Add(CodeLabel);
            form.Controls.Add(CustomerCode);
            form.Controls.Add(DepositLabel);
            form.Controls.Add(Deposit);
            form.Controls.Add(Compile);

            form.KeyDown += CloseWhenEscaped;

            if (form.ShowDialog() == DialogResult.OK)
            {
                DateAndShare dateAndShare = new()
                { 
                    TransactionDate = TransactionDate.Value, 
                    DueDate = DueDate.Value,
                    CustomerCode = CustomerCode.Text,
                    Deposit = Deposit.Text == "" ? 0 : Convert.ToInt64(Deposit.Text.Replace(",", ""))
                };
                return dateAndShare;
            }
            else { return null; }
        }

        private void CustomReport(List<DailyReport> DailyReportListStock, List<DailyReport> DailyReportListCash, string desc = "")
        {
            DateAndShare dateAndShare = ShowCustomReportForm("Create Custom Report") ?? new() 
            { 
                TransactionDate = DateTime.UnixEpoch, 
                DueDate = DateTime.UnixEpoch,
                CustomerCode = ""
            };
            DateTime TransactionDate = dateAndShare.TransactionDate;
            DateTime DueDate = dateAndShare.DueDate;
            string customerCode = dateAndShare.CustomerCode;
            long depositWithdraw = dateAndShare.Deposit;
            if (TransactionDate == DateTime.UnixEpoch) return;

            DailyReportListStock = DailyReportListStock.Where(a => a.CustomerCode == customerCode).ToList();
            DailyReportListCash = DailyReportListCash.Where(a => a.CustomerCode == customerCode).ToList();
            if(DailyReportListStock.Count == 0)
            {
                MessageBox.Show("Error: Customer Code not found in today's transaction!", "Customer not found!");
                return;
            }


            List<BrokerageInfo> BrokerageInfos = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);

            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
            PdfDocument document = new();
            //Adds the first page
            PdfPage page = document.AddPage();
            //Drawing in a PDF Page will require XGraphics
            XGraphics gfx = XGraphics.FromPdfPage(page);

            //Fonts used
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            XFont font1 = new("Calibri", 9, XFontStyle.Bold);
            XFont font2 = new("Calibri", 9, XFontStyle.Regular);
            XFont font3 = new("Arial", 24, XFontStyle.Bold);

            DrawSpecimen(document, gfx);

            gfx.DrawString("Transaction Daily Report", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);

            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 65, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {TransactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 65, 412, 40), XStringFormats.CenterLeft);

            List<CustomReportCurrentAccount> currentAccountList = ConvertJsonToObject<List<CustomReportCurrentAccount>>(Paths.CustomReportCurrentAccount);
            CustomReportCurrentAccount currentAccount = currentAccountList.Find(a => a.CustomerCode == customerCode) ?? new()
            {
                LastTransactionDate = TransactionDate,
                CustomerCode = customerCode,
                BrokerageStocks = new(),
                CurrentCash = 0
            };
            
            List<CustomReportTracker> customTrackers = ConvertJsonToObject<List<CustomReportTracker>>(Paths.CustomReportTracker + "-" + customerCode + ".json");

            List<CustomReportTracker> matchingDates = customTrackers.FindAll(a => a.TransactionDate == TransactionDate);
            if (matchingDates.Count > 0)
            {
                CustomReportCurrentAccount temp = new()
                {
                    LastTransactionDate = TransactionDate,
                    CustomerCode = customerCode,
                    CurrentCash = matchingDates[0].InitialCash,
                    BrokerageStocks = matchingDates[0].BrokerStockDelta.Select(a => new BrokerageStock()
                    {
                        BrokerageCode = a.BrokerageCode,
                        CurrentStock = a.InitialBalance
                    }).ToList()
                };

                Debug.WriteLine(JsonConvert.SerializeObject(matchingDates));

                currentAccount = temp;

                customTrackers.RemoveAll(a => a.TransactionDate == TransactionDate);
            }

            //Add Tracker if share not found
            int index = customTrackers.FindIndex(a => a.CustomerCode == customerCode && a.TransactionDate == TransactionDate);
            if (index == -1)
            {
                customTrackers.Add(new CustomReportTracker
                {
                    TransactionDate = TransactionDate,
                    CustomerCode = customerCode,
                    BrokerStockDelta = new()

                });

                index = customTrackers.Count - 1;
            }
            CustomReportTracker matchingTracker = customTrackers[index];

            List<CustomerInfo> customerInfos = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);

            int y = 110;
            drawStockBalance();
            drawNewPage();
            drawCashflow();

            bool materai = customerInfos.Find(a => a.CustomerCode == customerCode)?.Materai ?? false;
            CreateTradeConfirmationPage(document, customerCode, $"{TransactionDate:dddd, dd - MMMM - yyy}", $"{DueDate:dddd, dd - MMMM - yyy}", materai);

            SaveAndOpenPDF(settings.PdfPath + $"/Reporting/{customerCode}", $"{TransactionDate.ToString("dd-MMM-yyy")}-{customerCode}", document);

            void drawNewPage()
            {
                page = document.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                DrawSpecimen(document, gfx);
                y = 25;
            }

            void drawStockBalance()
            {
                DrawGridHeader();
                DrawGridBody();

                void DrawGridHeader()
                {
                    gfx.DrawString("Broker", font1, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.Center);
                    gfx.DrawString("Share", font1, XBrushes.Black, new XRect(65, y, 40, 15), XStringFormats.Center);
                    gfx.DrawString("Initial Stock", font1, XBrushes.Black, new XRect(105, y, 70, 15), XStringFormats.Center);
                    gfx.DrawString("Buy (Lot)", font1, XBrushes.Black, new XRect(175, y, 70, 15), XStringFormats.Center);
                    gfx.DrawString("Sell (Lot)", font1, XBrushes.Black, new XRect(245, y, 70, 15), XStringFormats.Center);
                    gfx.DrawString("Nett (Lot)", font1, XBrushes.Black, new XRect(315, y, 70, 15), XStringFormats.Center);
                    gfx.DrawString("Current Stock", font1, XBrushes.Black, new XRect(385, y, 70, 15), XStringFormats.Center);
                    gfx.DrawString("Name", font1, XBrushes.Black, new XRect(455, y, 137, 15), XStringFormats.Center);
                    y += 15;
                }

                void DrawGridBody()
                {
                    List<PersonelTracker> personelTrackerList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);

                    //Add Tracker if broker not found
                    for (int i = 0; i < DailyReportListStock.Count; i++)
                    {
                        int brokerIndex = matchingTracker.BrokerStockDelta.FindIndex(a => a.BrokerageCode == DailyReportListStock[i].BrokerageCode);
                        long init = personelTrackerList.Find(a => a.BrokerageCode == DailyReportListStock[i].BrokerageCode && a.CustomerCode == customerCode)?.Stock ?? 0;

                        if(brokerIndex == -1)
                        {
                            matchingTracker.BrokerStockDelta.Add(new()
                            {
                                BrokerageCode = DailyReportListStock[i].BrokerageCode,
                                InitialBalance = init,
                                Buy = 0,
                                Sell = 0,
                                FinalBalance = init
                            });
                        }
                    }

                    WriteAsJson(Paths.PersonelTracker, personelTrackerList);

                    DailyReport? dailyReport = new();
                    personelTrackerList = personelTrackerList.OrderBy(a => a.BrokerageCode).Where(a => a.CustomerCode == customerCode).ToList();
                    string InitialAsString;
                    string QtyBuyAsString;
                    string QtySellAsString;
                    string QtyNetAsString;
                    string QtyFinalAsString;
                    string Emitten;
                    BrokerageStock brokerageStock;
                    for (int i = 0; i < matchingTracker.BrokerStockDelta.Count; i++)
                    {
                        int currentAccountIndex = currentAccount.BrokerageStocks.FindIndex(a => a.BrokerageCode == matchingTracker.BrokerStockDelta[i].BrokerageCode);
                        if (currentAccountIndex == -1)
                        {
                            brokerageStock = new()
                            {
                                BrokerageCode = matchingTracker.BrokerStockDelta[i].BrokerageCode,
                                CurrentStock = matchingTracker.BrokerStockDelta[i].InitialBalance,
                            };
                            currentAccount.BrokerageStocks.Add(brokerageStock);
                        }
                        else
                        {
                            brokerageStock = currentAccount.BrokerageStocks[currentAccountIndex];
                        }

                        dailyReport.QtyBuy = 0;
                        dailyReport.QtySell = 0;
                        List<DailyReport> dailyReports = DailyReportListStock.FindAll(a => a.BrokerageCode == matchingTracker.BrokerStockDelta[i].BrokerageCode)!;
                        for (int k = 0; k < dailyReports.Count; k++)
                        {
                            dailyReport.QtyBuy += dailyReports[k].QtyBuy;
                            dailyReport.QtySell += dailyReports[k].QtySell;
                        }
                        long stockBrokerage = brokerageStock.CurrentStock;

                        InitialAsString = stockBrokerage % 100 == 0 ? $"{stockBrokerage / 100:n0}" : $"{Convert.ToDecimal(stockBrokerage) / 100:n2}";
                        QtyBuyAsString = dailyReport.QtyBuy % 100 == 0 ? $"{dailyReport.QtyBuy / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy) / 100:n2}";
                        QtySellAsString = dailyReport.QtySell % 100 == 0 ? $"{dailyReport.QtySell / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtySell) / 100:n2}";
                        QtyNetAsString = (dailyReport.QtyBuy - dailyReport.QtySell) % 100 == 0 ? $"{(dailyReport.QtyBuy - dailyReport.QtySell) / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy - dailyReport.QtySell) / 100:n2}";
                        QtyNetAsString = dailyReport.QtyBuy > dailyReport.QtySell ? QtyNetAsString : $"({QtyNetAsString})";
                        QtyFinalAsString = (dailyReport.QtyBuy - dailyReport.QtySell + stockBrokerage) % 100 == 0 ? $"{(dailyReport.QtyBuy - dailyReport.QtySell + stockBrokerage) / 100:n0}" : $"{Convert.ToDecimal(dailyReport.QtyBuy - dailyReport.QtySell + stockBrokerage) / 100:n2}";
                        Emitten = BrokerageInfos.Find(b => b.BrokerageCode == matchingTracker.BrokerStockDelta[i].BrokerageCode)?.BrokerageName ?? "N/A";

                        gfx.DrawString(matchingTracker.BrokerStockDelta[i].BrokerageCode, font2, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.CenterLeft);
                        gfx.DrawString(customerCode, font2, XBrushes.Black, new XRect(65, y, 40, 15), XStringFormats.Center);
                        gfx.DrawString(InitialAsString, font2, XBrushes.Black, new XRect(105, y, 60, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtyBuyAsString, font2, XBrushes.Black, new XRect(175, y, 60, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtySellAsString, font2, XBrushes.Black, new XRect(245, y, 60, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtyNetAsString, font2, XBrushes.Black, new XRect(315, y, 60, 15), XStringFormats.CenterRight);
                        gfx.DrawString(QtyFinalAsString, font2, XBrushes.Black, new XRect(385, y, 60, 15), XStringFormats.CenterRight);
                        gfx.DrawString(Emitten, font2, XBrushes.Black, new XRect(455, y, 137, 15), XStringFormats.CenterLeft);
                        gfx.DrawLine(XPens.Black, 25, y, 587, y);
                        y += 15;
                        if (y > page.Height - 25) { drawNewPage(); }

                        brokerageStock.CurrentStock = dailyReport.QtyBuy - dailyReport.QtySell + stockBrokerage;
                        currentAccount.BrokerageStocks.RemoveAll(a => a.BrokerageCode == matchingTracker.BrokerStockDelta[i].BrokerageCode);
                        currentAccount.BrokerageStocks.Add(brokerageStock);
                        customTrackers[index].BrokerStockDelta[i].Buy = dailyReport.QtyBuy;
                        customTrackers[index].BrokerStockDelta[i].Sell = dailyReport.QtySell;
                        customTrackers[index].BrokerStockDelta[i].FinalBalance = dailyReport.QtyBuy - dailyReport.QtySell + stockBrokerage;
                    }
                }
            }

            void drawCashflow(){
                gfx.DrawString("CASH / STOCK POSITION", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.Center);
                gfx.DrawString(customerCode, font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.Center);
                y = 110;

                long netCustomer = (long)DailyReportListCash.Sum(a => -a.NetCustomer);
                long netStock = DailyReportListStock.Sum(a => a.QtyBuy - a.QtySell);

                long gross = 0;
                long materai = 0;
                string currentBrokerage = "";
                HashSet<string> BrokerageHash = new();

                for (int j = 0; j < DailyReportListCash.Count; j++)
                {
                    if (currentBrokerage != DailyReportListCash[j].BrokerageCode)
                    {
                        gross = 0;
                        currentBrokerage = DailyReportListCash[j].BrokerageCode;
                    }

                    gross += DailyReportListCash[j].GrossSell;
                    gross += DailyReportListCash[j].GrossBuy;

                    if ((gross >= Consts.MinGrossForMaterai || settings.AlwaysApplyMaterai) && DailyReportListCash[j].BrokerageCode.Length < 5)
                    {
                        BrokerageHash.Add(DailyReportListCash[j].BrokerageCode);
                    }
                }
                try
                {
                    materai -= customerInfos.Find(a => a.CustomerCode == customerCode)!.Materai && settings.IncludeMateraiInCashflow ? Consts.Materai * BrokerageHash.Count : 0;
                }
                catch { materai = 0; }

                matchingTracker.InitialCash = currentAccount.CurrentCash;
                matchingTracker.NetTransaction = netCustomer + materai;
                matchingTracker.DepositWithdraw = depositWithdraw;
                matchingTracker.FinalCash = currentAccount.CurrentCash + netCustomer + depositWithdraw + materai;
                matchingTracker.Description = desc;
                matchingTracker.NetStock = netStock;
                matchingTracker.FinalStock = currentAccount.BrokerageStocks.Sum(a => a.CurrentStock);
                try
                {
                    matchingTracker.AverageStock = -(decimal)netCustomer / (decimal)netStock;
                }
                catch (DivideByZeroException)
                {
                    matchingTracker.AverageStock = 0;
                }
                

                WriteAsJson(Paths.CustomReportTracker + "-" + customerCode + ".json", customTrackers);

                currentAccountList.RemoveAll(a => a.CustomerCode == customerCode);
                currentAccountList.Add(new()
                {
                    LastTransactionDate = DateTime.Now,
                    CustomerCode = customerCode,
                    CurrentCash = matchingTracker.FinalCash,
                    BrokerageStocks = currentAccount.BrokerageStocks
                });
                WriteAsJson(Paths.CustomReportCurrentAccount, currentAccountList);

                gfx.DrawString("Date", font1, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.Center);
                gfx.DrawString("Net B/S Cash", font1, XBrushes.Black, new XRect(65, y, 80, 15), XStringFormats.Center);
                gfx.DrawString("Depo/With", font1, XBrushes.Black, new XRect(145, y, 80, 15), XStringFormats.Center);
                gfx.DrawString("Desc", font1, XBrushes.Black, new XRect(225, y, 40, 15), XStringFormats.Center);
                gfx.DrawString("Final Cash", font1, XBrushes.Black, new XRect(265, y, 80, 15), XStringFormats.Center);
                gfx.DrawString("Net B/S Stock", font1, XBrushes.Black, new XRect(345, y, 80, 15), XStringFormats.Center);
                gfx.DrawString("Final Stock", font1, XBrushes.Black, new XRect(425, y, 80, 15), XStringFormats.Center);
                gfx.DrawString("Avg Stock", font1, XBrushes.Black, new XRect(505, y, 87, 15), XStringFormats.Center);
                y += 15;

                List<CustomReportTracker> monthlyTracker = customTrackers.Where(a => a.TransactionDate.Month == TransactionDate.Month).ToList();
                string netTransactionFormatted, depositWithdrawFormatted, netStockFormatted, avgStockFormatted;
                string netStockF, finalStockF;
                for (int i = 0; i < monthlyTracker.Count; i++)
                {
                    netTransactionFormatted = monthlyTracker[i].NetTransaction < 0 ? $"({-monthlyTracker[i].NetTransaction:n0})" : $"{monthlyTracker[i].NetTransaction:n0}";
                    depositWithdrawFormatted = monthlyTracker[i].DepositWithdraw < 0 ? $"({-monthlyTracker[i].DepositWithdraw:n0})" : $"{monthlyTracker[i].DepositWithdraw:n0}";
                    netStockF = monthlyTracker[i].NetStock % 100 == 0 ? $"{monthlyTracker[i].NetStock / 100:n0}" : $"{monthlyTracker[i].NetStock / 100:n2}";
                    netStockFormatted = monthlyTracker[i].NetStock < 0 ? $"({netStockF})" : netStockF;
                    finalStockF = monthlyTracker[i].FinalStock % 100 == 0 ? $"{monthlyTracker[i].FinalStock / 100:n0}" : $"{monthlyTracker[i].FinalStock / 100:n2}";
                    avgStockFormatted = monthlyTracker[i].AverageStock < 0 ? $"({-monthlyTracker[i].AverageStock:n2})" : $"{monthlyTracker[i].AverageStock:n2}";
                    gfx.DrawString($"{monthlyTracker[i].TransactionDate:dd-MMM-yy}", font2, XBrushes.Black, new XRect(25, y, 40, 15), XStringFormats.Center);
                    gfx.DrawString(netTransactionFormatted, font2, RedOrBlack(monthlyTracker[i].NetTransaction), new XRect(65, y, 70, 15), XStringFormats.CenterRight);
                    gfx.DrawString(depositWithdrawFormatted, font2, RedOrBlack(monthlyTracker[i].DepositWithdraw), new XRect(145, y, 70, 15), XStringFormats.CenterRight);
                    gfx.DrawString(monthlyTracker[i].Description, font2, XBrushes.Black, new XRect(225, y, 40, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{monthlyTracker[i].FinalCash:n0}", font2, XBrushes.Black, new XRect(265, y, 70, 15), XStringFormats.CenterRight);
                    gfx.DrawString(netStockFormatted, font2, RedOrBlack(monthlyTracker[i].NetStock), new XRect(345, y, 70, 15), XStringFormats.CenterRight);
                    gfx.DrawString(finalStockF, font2, XBrushes.Black, new XRect(425, y, 70, 15), XStringFormats.CenterRight);
                    gfx.DrawString(avgStockFormatted, font2, RedOrBlack(monthlyTracker[i].AverageStock), new XRect(505, y, 77, 15), XStringFormats.CenterRight);
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    y += 15;
                    if (y > page.Height - 25) { drawNewPage(); }
                }
            }

            XBrush RedOrBlack(decimal number)
            {
                return number < 0 ? XBrushes.Red : XBrushes.Black;
            }
        }

        private void CreateCustomReportTracker()
        {

        }
        private void ShowCurrentAccountForm()
        {
            Form form = new Form()
            {
                Text = "Edit Stock and Cash",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 160,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label CodeLabel = new();
            CodeLabel.Text = "Customer Code:";
            CodeLabel.SetBounds(10, 10, 220, 20);

            ComboBox CustomerCode = new();
            CustomerCode.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerCodeList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerCodeList.Add(CustomerInfoList[i].CustomerCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }
            CustomerCode.DataSource = CustomerCodeList;
            CustomerCode.SetBounds(230, 10, 250, 20);

            System.Windows.Forms.Button Edit = new();
            Edit.Text = "Edit";
            Edit.DialogResult = DialogResult.OK;
            form.AcceptButton = Edit;
            Edit.SetBounds(200, 50, 110, 40);

            form.Controls.Add(CodeLabel);
            form.Controls.Add(CustomerCode);
            form.Controls.Add(Edit);

            form.KeyDown += CloseWhenEscaped;

            if (form.ShowDialog() == DialogResult.OK)
            {
                ShowCustomReportCurrentAccount(CustomerCode.Text);
            }
        }

        private void ShowCustomReportCurrentAccount(string customerCode)
        {
            DataGridViewTextBoxColumn _BrokerageCode = new();
            _BrokerageCode.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _BrokerageCode.DataPropertyName = "BrokerageCode";
            _BrokerageCode.FillWeight = 2F;
            _BrokerageCode.HeaderText = "Brokerage";
            _BrokerageCode.MinimumWidth = 6;
            _BrokerageCode.Name = "_BrokerageCode";
            DataGridViewTextBoxColumn _Stock = new();
            _Stock.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Stock.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            _Stock.DataPropertyName = "CurrentStock";
            _Stock.FillWeight = 6F;
            _Stock.HeaderText = "Stock";
            _Stock.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
            _Stock.MinimumWidth = 6;
            _Stock.Name = "_Stock";
            _Stock.DefaultCellStyle.Format = "n0";

            List<CustomReportCurrentAccount> currentAccounts = ConvertJsonToObject<List<CustomReportCurrentAccount>>(Paths.CustomReportCurrentAccount);
            CustomReportCurrentAccount currentAccount = currentAccounts.Find(a => a.CustomerCode == customerCode) ?? new();

            Form PersonelForm = new()
            {
                Text = "Balance Customer",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 610,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            DataGridView dataGridView = new();
            dataGridView.Columns.AddRange(new DataGridViewColumn[] { _BrokerageCode, _Stock });
            dataGridView.RowHeadersVisible = false;
            dataGridView.DataSource = currentAccount?.BrokerageStocks ?? new List<BrokerageStock>();
            dataGridView.RowTemplate.Height = 20;
            dataGridView.AutoGenerateColumns = false;
            dataGridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView.SetBounds(10, 10, 470, 430);
            SetDoubleBuffer(dataGridView, true);

            Label CashLabel = new();
            CashLabel.Text = "Cash";
            CashLabel.SetBounds(10, 450, 220, 20);

            TextBox Cash = new();
            Cash.Text = $"{currentAccount?.CurrentCash ?? 0:n0}";
            Cash.GotFocus += Text_SelectAll;
            Cash.TextChanged += UpdateLocaleString;
            Cash.SetBounds(230, 450, 250, 20);

            System.Windows.Forms.Button Edit = new();
            Edit.Text = "Edit";
            Edit.DialogResult = DialogResult.OK;
            PersonelForm.AcceptButton = Edit;
            Edit.SetBounds(200, 490, 110, 40);

            dataGridView.CellDoubleClick += (s, e) => { EditCustomTrackers(s!, e, currentAccount!); };
            PersonelForm.KeyDown += CloseWhenEscaped;

            PersonelForm.Controls.Add(dataGridView);
            PersonelForm.Controls.Add(CashLabel);
            PersonelForm.Controls.Add(Cash);
            PersonelForm.Controls.Add(Edit);

            if (PersonelForm.ShowDialog() == DialogResult.OK)
            {
                long cash = Cash.Text == "" ? 0 : Convert.ToInt64(Cash.Text!.Replace(",", ""));
                currentAccount!.CurrentCash = cash;
                WriteAsJson(Paths.CustomReportCurrentAccount, currentAccounts);
            }
        }

        private void EditCustomTrackers(object sender, DataGridViewCellEventArgs e, CustomReportCurrentAccount currentAccount)
        {
            int row = e.RowIndex;
            DataGridView dataGridView = (DataGridView)sender;

            Form form = new()
            {
                Text = $"{currentAccount.BrokerageStocks[row].BrokerageCode} Current Stock",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 510,
                Height = 150,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label StockLabel = new();
            StockLabel.Text = "Balance";
            StockLabel.SetBounds(10, 10, 220, 20);

            System.Windows.Forms.TextBox Stock = new();
            Stock.Text = $"{currentAccount.BrokerageStocks[row].CurrentStock:n0}";
            Stock.SetBounds(230, 10, 250, 20);

            System.Windows.Forms.Button Compile = new();
            Compile.Text = "Edit";
            Compile.DialogResult = DialogResult.OK;
            form.AcceptButton = Compile;
            Compile.SetBounds(200, 50, 110, 40);

            form.Controls.Add(StockLabel);
            form.Controls.Add(Stock);
            form.Controls.Add(Compile);

            Stock.TextChanged += UpdateLocaleString;

            if (form.ShowDialog() == DialogResult.OK)
            {
                long stock = Stock.Text == "" ? 0 : Convert.ToInt64(Stock.Text!.Replace(",", ""));
                currentAccount.BrokerageStocks[row].CurrentStock = stock;
                dataGridView.DataSource = null;
                dataGridView.DataSource = currentAccount.BrokerageStocks;
                List<CustomReportCurrentAccount> currentAccounts = ConvertJsonToObject<List<CustomReportCurrentAccount>>(Paths.CustomReportCurrentAccount);
                currentAccounts.RemoveAll(a => a.CustomerCode == currentAccount.CustomerCode);
                currentAccounts.Add(currentAccount);
                WriteAsJson(Paths.CustomReportCurrentAccount, currentAccounts);
            }
        }

        //Auth Check
        private void PerformAuthCheck()
        {
            Directory.CreateDirectory("../data");
            string key;
            if (!File.Exists(Paths.AuthCheck)) { var authFile = File.Create(Paths.AuthCheck); authFile.Close(); }
            key = File.ReadAllText(Paths.AuthCheck);
            if (KeyMatch(key)) { return; }
            else
            {
                Form AuthForm = new()
                {
                    Text = "Initialization",
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    StartPosition = FormStartPosition.CenterScreen,
                    KeyPreview = true,
                    Width = 500,
                    Height = 200,
                    Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                    MaximizeBox = false
                };

                Label Code = new();
                Code.Text = "Your ID";
                Code.SetBounds(10, 10, 460, 30);

                RSACryptoServiceProvider rsa = new(2048);
                rsa.PersistKeyInCsp = false;
                rsa.FromXmlString("<RSAParameters xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\"><Exponent>AQAB</Exponent><Modulus>1oMZopXCqdUmPnEvTHSGj2r5Q4pzeziD5O4zIZ6EnlatOLb3Qh5OK0Io4NOGyYHl/h09Vy5fQZKPmVofBChdyWC3FSXvyxQyH0rYXLiX2+yC9yj0K6D+s4OvhOAfyuNkxQwRd2TmwOk7WnJucZMW59Uvdx57XrJIlDy7Vlve/jdmJ+DnjnT4apxOujas8rTFUd8DoaKdIkA/eyJcgJ8nJjayBzwK7GfFvTZPhfznNyyvhHKA3idkT1UaV/SbsEQNSzlCz7L/5TYxQTw/khQWqaZE+V8SekXInBc/FW+02jV38vGvxGKkR5n6iiMOqXTbEI6Z4xQCjay/cMtedO5uSQ==</Modulus></RSAParameters>");

                System.Windows.Forms.TextBox ID = new();
                ID.Text = BitConverter.ToString(rsa.Encrypt(Encoding.UTF8.GetBytes(GetMachineID() + "Gh7Sj_)ksuPDqn2kZ"), true)).Replace("-", "");
                ID.ReadOnly = true;
                ID.SetBounds(10, 40, 460, 30);

                Label Instructions = new();
                Instructions.Text = "Please enter the activation code";
                Instructions.SetBounds(10, 70, 460, 30);

                System.Windows.Forms.TextBox Key = new();
                Key.SetBounds(10, 100, 460, 30);

                System.Windows.Forms.Button Enter = new();
                AuthForm.AcceptButton = Enter;

                AuthForm.Controls.Add(Code);
                AuthForm.Controls.Add(ID);
                AuthForm.Controls.Add(Instructions);
                AuthForm.Controls.Add(Key);

                ID.KeyDown += (s, e) => { if (e.Control && e.KeyCode == Keys.A) { ID.SelectAll(); } };
                Enter.Click += (s, e) => { if (KeyMatch(Key.Text)) { File.WriteAllText(Paths.AuthCheck, Key.Text); AuthForm.Close(); } else { Key.Text = ""; MessageBox.Show("Incorrect Key"); } };
                AuthForm.Closing += (s, e) => { if (!KeyMatch(Key.Text)) { this.Close(); } };

                AuthForm.ShowDialog();
            }
        }

        private static bool AuthCheckData()
        {
            {
                Form AuthForm = new()
                {
                    Text = "Confirm Access",
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    StartPosition = FormStartPosition.CenterScreen,
                    KeyPreview = true,
                    Width = 500,
                    Height = 200,
                    Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                    MaximizeBox = false
                };

                Label Code = new();
                Code.Text = "Access ID";
                Code.SetBounds(10, 10, 460, 30);

                RSACryptoServiceProvider rsa = new(2048);
                rsa.PersistKeyInCsp = false;
                rsa.FromXmlString("<RSAParameters xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\"><Exponent>AQAB</Exponent><Modulus>1oMZopXCqdUmPnEvTHSGj2r5Q4pzeziD5O4zIZ6EnlatOLb3Qh5OK0Io4NOGyYHl/h09Vy5fQZKPmVofBChdyWC3FSXvyxQyH0rYXLiX2+yC9yj0K6D+s4OvhOAfyuNkxQwRd2TmwOk7WnJucZMW59Uvdx57XrJIlDy7Vlve/jdmJ+DnjnT4apxOujas8rTFUd8DoaKdIkA/eyJcgJ8nJjayBzwK7GfFvTZPhfznNyyvhHKA3idkT1UaV/SbsEQNSzlCz7L/5TYxQTw/khQWqaZE+V8SekXInBc/FW+02jV38vGvxGKkR5n6iiMOqXTbEI6Z4xQCjay/cMtedO5uSQ==</Modulus></RSAParameters>");

                System.Windows.Forms.TextBox ID = new();
                string IDNow = GetMachineIDNow();
                ID.Text = BitConverter.ToString(rsa.Encrypt(Encoding.UTF8.GetBytes(IDNow + "Gh7Sj_)ksuPDqn2kZ"), true)).Replace("-", "");
                ID.ReadOnly = true;
                ID.SetBounds(10, 40, 460, 30);

                Label Instructions = new();
                Instructions.Text = "Please enter the access code";
                Instructions.SetBounds(10, 70, 460, 30);

                System.Windows.Forms.TextBox Key = new();
                Key.SetBounds(10, 100, 460, 30);

                System.Windows.Forms.Button Enter = new();
                AuthForm.AcceptButton = Enter;

                AuthForm.Controls.Add(Code);
                AuthForm.Controls.Add(ID);
                AuthForm.Controls.Add(Instructions);
                AuthForm.Controls.Add(Key);

                ID.KeyDown += (s, e) => { if (e.Control && e.KeyCode == Keys.A) { ID.SelectAll(); } };
                Enter.Click += (s, e) => { if (KeyMatch(IDNow, Key.Text)) {AuthForm.DialogResult = DialogResult.OK; } else { Key.Text = ""; MessageBox.Show("Incorrect Access Code"); } };

                AuthForm.ShowDialog();
                if(AuthForm.DialogResult == DialogResult.OK)
                {
                    return true;
                }
                return false;
            }
        }

        private bool KeyMatch(string text)
        {
            try
            {
                return BitConverter.ToString(ToSha256(Encoding.UTF8.GetBytes(GetMachineID()))) == BitConverter.ToString(Convert.FromBase64String(text));
            }
            catch
            {
                return false;
            }
        }

        private static bool KeyMatch(string id, string text)
        {
            try
            {
                return BitConverter.ToString(ToSha256(Encoding.UTF8.GetBytes(id))) == BitConverter.ToString(Convert.FromBase64String(text));
            }
            catch
            {
                return false;
            }
        }

        private static byte[] ToSha256(byte[] text)
        {
            using (SHA256 sha = SHA256.Create())
            {
                // ComputeHash - returns byte array
                return sha.ComputeHash(text);
            }
        }

        private string GetMachineID()
        {
            //MessageBox.Show(ThumbPrint.Value());
            return ThumbPrint.Value() + DateTime.Now.ToString("yyyyy");
        }

        private static string GetMachineIDNow()
        {
            return ThumbPrint.Value() + DateTime.Now.ToString("yyyyy-MM-dd-HH-mm-ss-ff");
        }

        public static CompanyData parseCompanyData()
        {
            CompanyData _object = new CompanyData();
            string path = Paths.CompanyData;
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            try { string text = File.ReadAllText(path); if (text == "") { return _object; } _object = JsonConvert.DeserializeObject<CompanyData>(AesOperation.DecryptString("a1238509b6cc63e89b1a6c48239e7c4c", text))!; }
            catch (FormatException) { string text = File.ReadAllText(path); _object = ConvertJsonToObject<CompanyData>(path); File.WriteAllText(path, AesOperation.EncryptString("a1238509b6cc63e89b1a6c48239e7c4c", JsonConvert.SerializeObject(_object))); }
            catch (Exception ex) { Directory.CreateDirectory(path.Remove(index)); File.Delete(path); File.WriteAllText(path, AesOperation.EncryptString("a1238509b6cc63e89b1a6c48239e7c4c", JsonConvert.SerializeObject(_object))); }
            return _object;
        }

        public static void encryptCompanyData(CompanyData companyData)
        {string path = Paths.CompanyData;
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            Directory.CreateDirectory(path.Remove(index));
            File.WriteAllText(path, AesOperation.EncryptString("a1238509b6cc63e89b1a6c48239e7c4c", JsonConvert.SerializeObject(companyData)));
        }

        public class ThumbPrint
        {
            private static string fingerPrint = string.Empty;
            public static string Value()
            {
                if (string.IsNullOrEmpty(fingerPrint))
                {
                    fingerPrint = GetHash("BASE >> " + baseId() + "\nDISK >> " + diskId());
                }
                return fingerPrint;
            }
            private static string GetHash(string s)
            {
                MD5 sec = MD5.Create();
                ASCIIEncoding enc = new ASCIIEncoding();
                byte[] bt = enc.GetBytes(s);
                return GetHexString(sec.ComputeHash(bt));
            }
            private static string GetHexString(byte[] bt)
            {
                string s = string.Empty;
                for (int i = 0; i < bt.Length; i++)
                {
                    byte b = bt[i];
                    int n, n1, n2;
                    n = (int)b;
                    n1 = n & 15;
                    n2 = (n >> 4) & 15;
                    if (n2 > 9)
                        s += ((char)(n2 - 10 + (int)'A')).ToString();
                    else
                        s += n2.ToString();
                    if (n1 > 9)
                        s += ((char)(n1 - 10 + (int)'A')).ToString();
                    else
                        s += n1.ToString();
                    if ((i + 1) != bt.Length && (i + 1) % 2 == 0) s += "-";
                }
                return s;
            }
            #region Original Device ID Getting Code
            //Return a hardware identifier
            private static string identifier(string wmiClass, string wmiProperty, string wmiMustBeTrue)
            {
                string result = "";
                ManagementClass mc = new ManagementClass(wmiClass);
                ManagementObjectCollection moc = mc.GetInstances();
                foreach (ManagementObject mo in moc)
                {
                    if (mo[wmiMustBeTrue].ToString() == "True")
                    {
                        //Only get the first one
                        if (result == "")
                        {
                            try
                            {
                                result = mo[wmiProperty].ToString()!;
                                break;
                            }
                            catch
                            {
                            }
                        }
                    }
                }
                return result;
            }
            //Return a hardware identifier
            private static string identifier(string wmiClass, string wmiProperty)
            {
                string result = "";
                ManagementClass mc = new ManagementClass(wmiClass);
                ManagementObjectCollection moc = mc.GetInstances();
                foreach (ManagementObject mo in moc)
                {
                    //Only get the first one
                    if (result == "")
                    {
                        try
                        {
                            result = mo[wmiProperty].ToString()!;
                            break;
                        }
                        catch (Exception) { }
                    }
                }
                return result;
            }
            //Main physical hard drive ID
            private static string diskId()
            {
                return identifier("Win32_DiskDrive", "Model")
                + identifier("Win32_DiskDrive", "Manufacturer");
            }
            //Motherboard ID
            private static string baseId()
            {
                return identifier("Win32_BaseBoard", "Model")
                + identifier("Win32_BaseBoard", "SerialNumber");
            }
            #endregion
        }

        public class AesOperation
        {
            public static string EncryptString(string key, string plainText)
            {
                byte[] iv = new byte[16];
                byte[] array;

                using (Aes aes = Aes.Create())
                {
                    aes.Key = Encoding.UTF8.GetBytes(key);
                    aes.IV = iv;

                    ICryptoTransform encryptor = aes.CreateEncryptor(aes.Key, aes.IV);

                    using (MemoryStream memoryStream = new MemoryStream())
                    {
                        using (CryptoStream cryptoStream = new CryptoStream((Stream)memoryStream, encryptor, CryptoStreamMode.Write))
                        {
                            using (StreamWriter streamWriter = new StreamWriter((Stream)cryptoStream))
                            {
                                streamWriter.Write(plainText);
                            }

                            array = memoryStream.ToArray();
                        }
                    }
                }

                return Convert.ToBase64String(array);
            }

            public static string DecryptString(string key, string cipherText)
            {
                byte[] iv = new byte[16];
                byte[] buffer = Convert.FromBase64String(cipherText);

                using (Aes aes = Aes.Create())
                {
                    aes.Key = Encoding.UTF8.GetBytes(key);
                    aes.IV = iv;
                    ICryptoTransform decryptor = aes.CreateDecryptor(aes.Key, aes.IV);

                    using (MemoryStream memoryStream = new MemoryStream(buffer))
                    {
                        using (CryptoStream cryptoStream = new CryptoStream((Stream)memoryStream, decryptor, CryptoStreamMode.Read))
                        {
                            using (StreamReader streamReader = new StreamReader((Stream)cryptoStream))
                            {
                                return streamReader.ReadToEnd();
                            }
                        }
                    }
                }
            }
        }
    }

    //Classes used to organize data

    public class TradeData
    {
        //BS = 0 means buy, BS = 1 means sell
        public int No { get; set; }
        public bool BS { get; set; }

        [Newtonsoft.Json.JsonIgnore]
        public string BSString
        {
            get
            {
                string BSString = (BS) ? "Sell" : "Buy";
                return BSString;
            }
            set { }
        }
        public string CustomerCode { get; set; }
        public string CustomerName { get; set; }
        public string Brokerage { get; set; }
        public string Market { get; set; }
        public string ShareName { get; set; }
        public long Price { get; set; }
        public long Qty { get; set; }
        public long Value { get; set; }
        public long Fee { get; set; }
        public string PriceAsString { get; set; }
        public string QtyAsString { get; set; }
        public string ValueAsString { get; set; }
        public string FeeAsString { get; set; }

        [Newtonsoft.Json.JsonConstructor]
        public TradeData()
        {

        }

        public TradeData(int nno = -1, bool nBS = false, string nCustomerCode = "null", string nCustomerName = "null", string nBrokerage = "null", string nMarket = "null", string nShareName = "null", long nPrice = -1, long nQty = -1, decimal _fee = 0)
        {
            No = nno;
            BS = nBS;
            CustomerCode = nCustomerCode;
            CustomerName = nCustomerName;
            Brokerage = nBrokerage;
            Market = nMarket;
            ShareName = nShareName;
            Price = nPrice;
            Qty = nQty; //Saved as lots for Reguler / Tunia; otherwise, shares //TODO: Standardize
            Value = (Market.ToUpper() == "Negosiasi".ToUpper()) ? nPrice * nQty : nPrice * nQty * 100;
            Fee = Convert.ToInt64(Math.Round(Convert.ToDecimal(Value) * _fee / 100));
            PriceAsString = $"{Price.ToString("#,##0")}";
            QtyAsString = (Market == "Negosiasi") ? $"(Share) {nQty.ToString("#,##0")}" : $"{nQty.ToString("#,##0")}";
            ValueAsString = Value.ToString("#,##0");
            FeeAsString = Fee.ToString("#,##0");
        }
    }

    public class CompanyData
    {
        public static string Name { get; set; } = "";
        public static string Address { get; set; } = "";
        public List<BankDetail> BankDetails { get; set; }

        public CompanyData()
        {
            BankDetails = new List<BankDetail>();
        }

        public class BankDetail
        {
            public string BankAccount { get; set; }
            public string BankNumber { get; set; }
            public string BankName { get; set; }

            public BankDetail()
            {
                BankAccount = "";
                BankNumber = "";
                BankName = "";
            }
        }


        private static readonly JsonSerializerOptions _options = new() { DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull };
    }

    public class MonthlyReport
    {
        public DateTime PeriodStart { get; set; }
        public DateTime PeriodEnd { get; set; }
        public List<DailyReportCollection>? DailyReportCollections { get; set; }
    }

    public class DailyReportCollection
    {
        public DateTime TransactionDate { get; set; }
        public DateTime DueDate { get; set; }
        public List<DailyReport>? DailyReports { get; set; }

        public DailyReportCollection()
        {
            TransactionDate = DateTime.UnixEpoch;
            DueDate = DateTime.UnixEpoch;
            DailyReports = new();
        }
    }

    public class DailyReport
    {
        public string CustomerCode { get; set; }
        public string BrokerageCode { get; set; }
        public string ShareName { get; set; }
        public string GrossBuyAsString { get; set; }
        public string GrossSellAsString { get; set; }
        public string NetBrokerageAsString { get; set; }
        public long QtyBuy { get; set; }
        public long QtySell { get; set; }
        public long GrossBuy { get { return grossbuy; } set { grossbuy = value; GrossBuyAsString = value.ToString("n0", CultureInfo.GetCultureInfo("en-US")); } }
        public long GrossSell { get { return grosssell; } set { grosssell = value; GrossSellAsString = value.ToString("n0", CultureInfo.GetCultureInfo("en-US")); } }
        public double NetCustomer { get; set; }
        public double NetBrokerage { get { return netbrokerage; } set { netbrokerage = value; NetBrokerageAsString = value.ToString("n0", CultureInfo.GetCultureInfo("en-US")); } }

        private long grossbuy;
        private long grosssell;
        private double netbrokerage;

        public DailyReport() 
        {
            CustomerCode ??= "";
            BrokerageCode ??= "";
            ShareName ??= "";
            GrossBuyAsString ??= "Bad data";
            GrossSellAsString ??= "Bad data";
            NetBrokerageAsString ??= "Bad data";
        }
    }

    public class PersonelTracker
    {
        public string? CustomerCode { get; set; }
        public string? BrokerageCode { get; set; }
        public string? ShareName { get; set; }
        public long Stock { get { return stock; } set { stock = value; StockAsString = value.ToString("n0", CultureInfo.GetCultureInfo("en-US")); } }
        public string? StockAsString { get; set; }

        private long stock;
    }

    public class BalanceTracker
    {
        public string? Code { get; set; }
        public long Balance { get { return balance; } set { balance = value; BalanceAsString = value.ToString("n0", CultureInfo.GetCultureInfo("en-US")); } }
        public string? BalanceAsString { get; set; }
        private long balance;
    }

    public class Settings
    {
        //Make sure that all the bool properties are first and are in order
        public bool AutoArchive { get; set; }
        public bool AutoReopenForms { get; set; }
        public bool AutoSavePDF { get; set; }
        public bool AutoUpdateStock { get; set; }
        public bool AutoUpdateBalance { get; set; }
        public bool AlwaysApplyMaterai { get; set; }
        public bool IncludeMateraiInCashflow { get; set; }

        public string PdfPath { get; set; }
        public string ExcelPath { get; set; }

        public Settings()
        {
            AutoArchive = false;
            AutoReopenForms = true;
            AutoSavePDF = false;
            AutoUpdateStock = true;
            AutoUpdateBalance = true;
            AlwaysApplyMaterai = false;
            IncludeMateraiInCashflow = true;
            PdfPath = "../data";
            ExcelPath = "../data";
        }
    }

    public class Paths
    {
        public static string AuthCheck { get; } = "../data/authCheck.txt";
        public static string AuthCheckData { get; } = "../data/authCheckDT.txt";
        public static string CustomerData { get; } = "../data/customerData.json";
        public static string BrokerageData { get; } = "../data/brokerageData.json";
        public static string CompanyData { get; } = "../data/companyData.json";
        public static string Settings { get; } = "../data/settings.json";
        public static string TradeData { get; } = "../data/tradeData.json";
        public static string Archive { get; } = "../data/archive";
        public static string DailyReport { get; } = "../data/dailyReport";
        public static string MonthlyReport { get; } = "../data/monthlyReport";
        public static string DailyReportFront { get; } = "../data/dailyReport/front";
        public static string DailyReportBack { get; } = "../data/dailyReport/back";
        public static string MonthlyReportFront { get; } = "../data/monthlyReport/front";
        public static string MonthlyReportBack { get; } = "../data/monthlyReport/back";
        public static string PersonelTracker { get; } = "../data/personelTracker.json";
        public static string CustomerTracker { get; } = "../data/customerTracker.json";
        public static string BrokerageTracker { get; } = "../data/brokerageTracker.json";
        public static string CustomReportTracker { get; } = "../data/customTracker/customTracker";
        public static string CustomReportCurrentAccount { get; } = "../data/customTracker/customTrackerCA.json";
        public static string Images { get; } = "assets/Images";
    }

    public class Consts
    {
        public static int Materai { get; } = 10000;
        public static long MinGrossForMaterai { get; } = 10000000;
    }

    public class BrokerStockDelta
    {
        public string ShareName { get; set; } = "";
        public string BrokerageCode { get; set; } = "";
        public long InitialBalance { get; set; }
        public long Buy { get; set; }
        public long Sell { get; set; }
        public long FinalBalance { get; set; }

    }

    public class CustomReportTracker
    {
        public DateTime TransactionDate { get; set; }
        public string CustomerCode { get; set; } = "";
        public List<BrokerStockDelta> BrokerStockDelta { get; set; } = new();
        public long InitialCash { get; set; }
        public long NetTransaction { get; set; }
        public long DepositWithdraw { get; set; }
        public long FinalCash { get; set; }
        public string Description { get; set; } = "";
        public long NetStock { get; set; }
        public long FinalStock { get; set; }
        public Decimal AverageStock { get; set; }
    }

    public class CustomReportCurrentAccount
    {
        public DateTime LastTransactionDate { get; set; }
        public string CustomerCode { get; set; } = "";
        public List<BrokerageStock> BrokerageStocks { get; set; } = new();
        public long CurrentCash { get; set; }
    }

    public class BrokerageStock
    {
        public string BrokerageCode { get; set; } = "";
        public long CurrentStock { get; set; }
    }

    public class DateAndShare
    {
        public DateTime TransactionDate { get; set; }
        public DateTime DueDate { get; set; }
        public string CustomerCode { get; set; } = "";
        public long Deposit { get; set; }
    }
}