using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Globalization;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using System.Diagnostics;
using Newtonsoft.Json;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Reflection;
using OfficeOpenXml;
using System.Text.RegularExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateTime;
using Microsoft.VisualBasic;
using System;
using System.Net.Http.Headers;
using System.IO.IsolatedStorage;

namespace TCProgram
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            dataGridView1.AutoGenerateColumns = false;
            RefreshDataGridView();

            //Speeds up datagridview rendering
            SetDoubleBuffer(dataGridView1, true);
        }

        //Detects key down events

        private void Form1_KeyDown(object sender, KeyEventArgs e)
        {
            HashSet<Keys> ValidKeys = new() { Keys.F2, Keys.F4, Keys.F6, Keys.F7, Keys.F8, Keys.F9, Keys.F10 };
            if (!ValidKeys.Contains(e.KeyCode)) { return; }
            if (e.KeyCode == Keys.F2)
            {
                InputBox("Enter information", "Buy Form", false); return;
            }
            if (e.KeyCode == Keys.F4)
            {
                InputBox("Enter information", "Sell Form", true); return;
            }
            if (e.KeyCode == Keys.F6)
            {
                if (Control.ModifierKeys == Keys.Shift) { ShowPersonelTracker(); return; }
                if (Control.ModifierKeys == Keys.Control) { DailyReportCompile("Qty", true); return; }
                DailyReportCompile("Qty"); return;
            }
            if (e.KeyCode == Keys.F7)
            {
                if (Control.ModifierKeys == Keys.Control) { DailyReportCompile("Value", true); return; }
                DailyReportCompile("Value"); return;
            }
            if (e.KeyCode == Keys.F8)
            {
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
            CompanyData CompanyData = ConvertJsonToObject<CompanyData>(Paths.CompanyData);

            Form inputBox = new()
            {
                Text = "Data",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 265
            };

            Label CompanyNameLabel = new();
            CompanyNameLabel.Text = "Company Name:";
            CompanyNameLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.TextBox CompanyName = new();
            CompanyName.Text = CompanyData.Name;
            CompanyName.SetBounds(250, 10, 230, 20);

            Label AddressLabel = new();
            AddressLabel.Text = "Address:";
            AddressLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox Address = new();
            Address.Text = CompanyData.Address;
            Address.SetBounds(250, 40, 230, 20);

            Label BankAccountLabel = new();
            BankAccountLabel.Text = "Rekening Bank:";
            BankAccountLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox BankAccount = new();
            BankAccount.Text = CompanyData.BankAccount;
            BankAccount.SetBounds(250, 70, 230, 20);

            Label BankNumberLabel = new();
            BankNumberLabel.Text = "Rekening Number:";
            BankNumberLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox BankNumber = new();
            BankNumber.Text = CompanyData.BankNumber;
            BankNumber.SetBounds(250, 100, 230, 20);

            Label BankNameLabel = new();
            BankNameLabel.Text = "Rekening Name:";
            BankNameLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox BankName = new();
            BankName.Text = CompanyData.BankName;
            BankName.SetBounds(250, 130, 230, 20);

            System.Windows.Forms.Button button = new();
            button.Text = "OK";
            button.DialogResult = DialogResult.OK;
            button.SetBounds(200, 165, 110, 40);

            inputBox.Controls.Add(CompanyNameLabel);
            inputBox.Controls.Add(CompanyName);
            inputBox.Controls.Add(AddressLabel);
            inputBox.Controls.Add(Address);
            inputBox.Controls.Add(BankAccountLabel);
            inputBox.Controls.Add(BankAccount);
            inputBox.Controls.Add(BankNumberLabel);
            inputBox.Controls.Add(BankNumber);
            inputBox.Controls.Add(BankNameLabel);
            inputBox.Controls.Add(BankName);
            inputBox.Controls.Add(button);

            DialogResult result = inputBox.ShowDialog();

            if (result == DialogResult.OK)
            {
                CompanyData NewCompanyData = new()
                {
                    BankName = BankName.Text,
                    Address = Address.Text,
                    BankNumber = BankNumber.Text,
                    BankAccount = BankAccount.Text,
                    Name = CompanyName.Text
                };
                WriteAsJson(Paths.CompanyData, NewCompanyData);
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
            string FilePath = SelectFile($"{Paths.Archive}\\", "Json Files (*.json) | *.json");

            if (FilePath == "") { return; }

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
                    if (result == DialogResult.Continue) { File.WriteAllText($"{Paths.Archive}/Trade-{DateTime.Now:yyyy-MM-dd-HH-mm}.json", File.ReadAllText(Paths.TradeData)); }
                    File.WriteAllText(Paths.TradeData, File.ReadAllText(FilePath));
                }
                catch (Exception ex) { MessageBox.Show("An error occured: " + ex); }
                RefreshDataGridView();
            }
        }

        private void SaveButton_Click(object sender, EventArgs e)
        {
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
            string FilePath = SelectFile(settings.ExcelPath, "Excel Spreadsheets (*.xlsx) | *.xlsx");
            if (FilePath == "") { return; }
            FileInfo existingFile = new(FilePath);
            using ExcelPackage package = new(existingFile);
            for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
            {
                string header = package.Workbook.Worksheets[i].Cells[1, 1].GetValue<string>();
                if (header == null) { continue; }
                header = Regex.Replace(header, @"\s", "");
                if (string.Equals(header, "BUY", StringComparison.CurrentCultureIgnoreCase))
                {
                    AddExcelData(package.Workbook.Worksheets[i], true);
                }
                else if (string.Equals(header, "SELL", StringComparison.CurrentCultureIgnoreCase))
                {
                    AddExcelData(package.Workbook.Worksheets[i], false);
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
            Materai.SetBounds(250, 100, 230, 20);

            System.Windows.Forms.Button Compile = new();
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

            if (InputBox.ShowDialog() == DialogResult.OK)
            {
                CreateTradeConfirmationPDF(TransactionDate.Value.ToString("dddd, dd MMMM yyyy"), DueDate.Value.ToString("dddd, dd MMMM yyyy"), CustomerCode.SelectedIndex, Materai.Checked);
            }
        }

        //Method for creating TC back

        void CreateTradeConfirmationPDF(string TransactionDate = "", string DueDate = "", int Index = 0, bool Materai = false)
        {
            //Create PDF Document
            //Default size if 612 x 729 (Letter Paper)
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
            long _TotalBrokerageFee = 0;
            long _TotalNetBuy = 0;
            long _TotalNetSell = 0;

            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            CustomerInfo CustomerData = CustomerInfoList[Index];
            CompanyData CompanyData = ConvertJsonToObject<CompanyData>(Paths.CompanyData);

            //Margin of 25 on all sides (Buttom margin is reduced to 10 to better fit summation)

            gfx.DrawString(CompanyData.Name, font1, XBrushes.Black,
            new XRect(25, 25, 400, 18), XStringFormats.CenterLeft);
            List<string> Address = CompanyData.Address!.Split(";").Select(element => element.Trim()).ToList();
            int LineCount = (Address.Count > 3) ? 3 : Address.Count;
            for (int i = 0; i < LineCount; i++)
            {
                gfx.DrawString(Address[i], font1, XBrushes.Black,
                new XRect(25, 43 + (i * 18), 400, 18), XStringFormats.CenterLeft);
            }

            //Draws box for materai
            /*gfx.DrawRectangle(XPens.Black, new XRect(437, 25, 150, 20));
            gfx.DrawRectangle(XPens.Black, new XRect(437, 45, 150, 30));
            gfx.DrawString("BEA MATERAI LUNAS", font2, XBrushes.Black,
            new XRect(437, 25, 150, 20), XStringFormats.Center);
            gfx.DrawString("Rp. 10.000,-", font2, XBrushes.Black,
            new XRect(437, 45, 150, 30), XStringFormats.Center);*/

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

            DrawGridHeader(250, "BUY INVOICE", gfx);

            //Find the trade data corresponding to the customer
            List<TradeData> tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeList.Count < 1) { MessageBox.Show("Data not found"); return; }
            tradeList = SortList(tradeList, "Price", true);
            tradeList = SortList(tradeList, "BSString", true);
            tradeList = SortList(tradeList, "ShareName", true);
            tradeList = ReconcileList();
            RefreshDataGridView();
            List<TradeData> CustomerTradeList = new();
            List<TradeData> CustomerBuyList = new();
            List<TradeData> CustomerSellList = new();
            try
            {
                for (int i = 0; i < tradeList.Count; i++)
                {
                    if (tradeList[i].CustomerCode == CustomerData.CustomerCode) { CustomerTradeList.Add(tradeList[i]); }
                    continue;
                }
                for (int i = 0; i < CustomerTradeList.Count; i++)
                {
                    //In class false means buy, elsewhere true means buy
                    //TODO: fix discrepancy
                    if (CustomerTradeList[i].BSString == "Sell") { CustomerSellList.Add(CustomerTradeList[i]); }
                    else { CustomerBuyList.Add(CustomerTradeList[i]); }
                }
            }

            catch (Exception ex) { MessageBox.Show("An error occured: " + ex); }
            if (CustomerTradeList.Count < 1) { return; }

            //Creates buy invoice content
            if (CustomerBuyList.Count == 0) { DrawSellInvoice(285, gfx); }
            for (int i = 0; i < CustomerBuyList.Count; i++)
            {
                if (i >= 25) { NewPage(i, true); break; } //Creates a new page if space has run out
                DrawGridBody(285 + 15 * i, i, true, gfx);
                if (i == CustomerBuyList.Count - 1) { DrawSellInvoice(300 + 15 * i, gfx); }
            }

            void DrawGridHeader(int y, string title, XGraphics gfxPage)
            {
                gfxPage.DrawString(title, font1, XBrushes.Black,
                new XRect(25, y, 500, 18), XStringFormats.CenterLeft);
                gfxPage.DrawLine(XPens.Black, 25, y + 20, 587, y + 20);
                gfxPage.DrawString("No.", font2, XBrushes.Black,
                new XRect(25, y + 20, 25, 14), XStringFormats.Center);
                gfxPage.DrawString("Share Code", font2, XBrushes.Black,
                new XRect(50, y + 20, 50, 14), XStringFormats.Center);
                gfxPage.DrawString("Market", font2, XBrushes.Black,
                new XRect(100, y + 20, 50, 14), XStringFormats.Center);
                gfxPage.DrawString("Price", font2, XBrushes.Black,
                new XRect(150, y + 20, 50 - 10, 14), XStringFormats.Center);
                gfxPage.DrawString("Quantity(Lot)", font2, XBrushes.Black,
                new XRect(200, y + 20, 50, 14), XStringFormats.Center);
                gfxPage.DrawString("Quantity(Share)", font2, XBrushes.Black,
                new XRect(250, y + 20, 75, 14), XStringFormats.Center);
                gfxPage.DrawString("Gross Amount", font2, XBrushes.Black,
                new XRect(325, y + 20, 90, 14), XStringFormats.Center);
                gfxPage.DrawString("Brokerage Fee", font2, XBrushes.Black,
                new XRect(415, y + 20, 75, 14), XStringFormats.Center);
                gfxPage.DrawString("Net Amount", font2, XBrushes.Black,
                new XRect(490, y + 20, 97, 14), XStringFormats.Center);
                gfxPage.DrawLine(XPens.Black, 25, y + 35, 587, y + 35);
            }

            void DrawGridBody(int y, int i, bool BuyOrSell, XGraphics gfxPage) //Buy is true, Sell is false
            {
                int RightMargin = 10;
                int LeftMargin = 10;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                gfxPage.DrawString(Convert.ToString(i + 1), font2, XBrushes.Black,
                new XRect(25, y, 25, 14), XStringFormats.Center);
                gfxPage.DrawString(CustomerBSList[i].ShareName, font2, XBrushes.Black,
                new XRect(50 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfxPage.DrawString(CustomerBSList[i].Market, font2, XBrushes.Black,
                new XRect(100 + LeftMargin, y, 50, 14), XStringFormats.CenterLeft);
                gfxPage.DrawString($"{CustomerBSList[i].Price:n0}", font2, XBrushes.Black,
                new XRect(150, y, 50 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                long ShareQty = (CustomerBSList[i].Market == "Negosiasi") ? CustomerBSList[i].Qty : CustomerBSList[i].Qty * 100;
                string QtyLotAsString = ((Convert.ToDecimal(ShareQty) / 100) % 1 == 0) ? $"{Convert.ToDecimal(ShareQty) / 100:n0}" : $"{Convert.ToDecimal(ShareQty) / 100:n2}";
                gfxPage.DrawString(QtyLotAsString, font2, XBrushes.Black,
                new XRect(200, y, 50 - RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawString($"{ShareQty:n0}", font2, XBrushes.Black,
                new XRect(250, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawString($"{CustomerBSList[i].Price * ShareQty:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                decimal fee = (BuyOrSell) ? Convert.ToDecimal(CustomerData.BuyFee) / 100 : Convert.ToDecimal(CustomerData.SellFee) / 100;
                gfxPage.DrawString($"{CustomerBSList[i].Price * ShareQty * fee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                fee = (BuyOrSell) ? fee : -fee;
                gfxPage.DrawString($"{CustomerBSList[i].Price * ShareQty * (1 + fee):n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);
            }

            void DrawSellInvoice(int y, XGraphics gfxPage)
            {
                if (y >= 690) { NewPage(0, true, true); return; }
                DrawTotal(y, true, gfxPage);
                DrawGridHeader(y + 20, "SELL INVOICE", gfxPage);
                if (CustomerSellList.Count == 0) { DrawTotal(y + 55, false, gfxPage); }
                int MaxItem = (729 - y - 25) / 15;
                for (int i = 0; i < CustomerSellList.Count; i++)
                {
                    if (i >= MaxItem) { NewPage(i, false); break; } //Creates a new page if space has run out
                    DrawGridBody(y + 55 + 15 * i, i, false, gfxPage);
                    if (i == CustomerSellList.Count - 1) { DrawTotal(y + 70 + 15 * i, false, gfxPage); }
                }
            }

            void DrawTotal(int y, bool BuyOrSell, XGraphics gfxPage)
            {
                int RightMargin = 10;
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                gfxPage.DrawString("Total", font2, XBrushes.Black,
                new XRect(25, y, 265, 14), XStringFormats.Center);
                decimal TotalGrossValue = 0;
                decimal TotalBrokerageFee = 0;
                decimal TotalNetAmount = 0;
                decimal fee = (BuyOrSell) ? Convert.ToDecimal(CustomerData.BuyFee) / 100 : Convert.ToDecimal(CustomerData.SellFee) / 100;
                decimal NetTotalFee = (BuyOrSell) ? 1 + fee : 1 - fee;
                for (int i = 0; i < CustomerBSList.Count; i++)
                {
                    long ShareQty = (CustomerBSList[i].Market == "Negosiasi") ? CustomerBSList[i].Qty : CustomerBSList[i].Qty * 100;
                    TotalGrossValue += CustomerBSList[i].Price * ShareQty;
                    TotalBrokerageFee += CustomerBSList[i].Price * ShareQty * fee;
                    TotalNetAmount += CustomerBSList[i].Price * ShareQty * NetTotalFee;
                }
                TotalGrossValue = Math.Round(TotalGrossValue);
                TotalBrokerageFee = Math.Round(TotalBrokerageFee);
                TotalNetAmount = Math.Round(TotalNetAmount);
                gfxPage.DrawString($"{TotalGrossValue:n0}", font2, XBrushes.Black,
                new XRect(325, y, 90 - RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(415, y, 75 - RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawString($"{TotalNetAmount:n0}", font2, XBrushes.Black,
                new XRect(490, y, 97 - 2 * RightMargin, 14), XStringFormats.CenterRight);
                gfxPage.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);

                //Caches value total for summation
                if (BuyOrSell) { _TotalGrossBuy = Convert.ToInt64(TotalGrossValue); _TotalNetBuy = Convert.ToInt64(TotalNetAmount); }
                else { _TotalGrossSell = Convert.ToInt64(TotalGrossValue); _TotalNetSell = Convert.ToInt64(TotalNetAmount); }
                _TotalBrokerageFee += Convert.ToInt64(TotalBrokerageFee);

                if (!BuyOrSell) { DrawSummationAndFooter(y + 15, gfxPage); }
            }

            void NewPage(int index, bool BuyOrSell, bool Override = false) //Buy is true, Sell is false
            {
                PdfPage newPage = document.AddPage();
                XGraphics newGfx = XGraphics.FromPdfPage(newPage);
                string title = (BuyOrSell) ? "BUY INVOICE" : "SELL INVOICE";
                if (Override) { DrawSellInvoice(60, newGfx); return; } //edge case for when total doesn't fit in page
                List<TradeData> CustomerBSList = (BuyOrSell) ? CustomerBuyList : CustomerSellList;
                DrawGridHeader(25, title, newGfx);
                for (int i = index; i < CustomerBSList.Count; i++)
                {
                    if (i >= index + 42) { NewPage(index + 42, true); break; } //Creates a new page if space has run out
                    DrawGridBody(60 + 15 * (i - index), i, BuyOrSell, newGfx);
                    if (i == CustomerBSList.Count - 1 && BuyOrSell) { DrawSellInvoice(75 + 15 * (i - index), newGfx); }
                    if (i == CustomerBSList.Count - 1 && !BuyOrSell) { DrawTotal(75 + 15 * (i - index), false, newGfx); }
                }
            }

            void DrawSummationAndFooter(int y, XGraphics gfxPage)
            {
                y += 10; //Top margin
                int LineHeight = 15;
                if (y >= 744 - 11 * LineHeight) { PdfPage newPage = document.AddPage(); gfxPage = XGraphics.FromPdfPage(newPage); y = 25; }

                //Calculation for materai
                int MateraiHeight = 0;
                int MateraiPrice = 0;
                if (Materai)
                {
                    MateraiHeight = 15;
                    string BrokerageTested = "";
                    List<TradeData> MateraiTradeList = new();
                    tradeList = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
                    for (int i = 0; i < tradeList.Count; i++)
                    {
                        if (tradeList[i].CustomerCode == CustomerData.CustomerCode) { MateraiTradeList.Add(tradeList[i]); }
                    }
                    MateraiTradeList = SortList(MateraiTradeList, "Brokerage");
                    int LotOrShare = (MateraiTradeList[0].Market == "Negosiasi") ? 1 : 100;
                    long GrossFeePerBrokerage = MateraiTradeList[0].Price * MateraiTradeList[0].Qty * 100;
                    if (GrossFeePerBrokerage > 10000000) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = MateraiTradeList[0].Brokerage; }
                    for (int i = 1; i < MateraiTradeList.Count; i++)
                    {
                        if (MateraiTradeList[i].Brokerage == BrokerageTested) { continue; }
                        LotOrShare = (MateraiTradeList[0].Market == "Negosiasi") ? 1 : 100;
                        if (MateraiTradeList[i].Brokerage == MateraiTradeList[i - 1].Brokerage) { GrossFeePerBrokerage += MateraiTradeList[i].Price * MateraiTradeList[i].Qty * LotOrShare; }
                        else { GrossFeePerBrokerage = MateraiTradeList[i].Price * MateraiTradeList[i].Qty * LotOrShare; }
                        if (GrossFeePerBrokerage > 10000000) { MateraiPrice += 10000; MateraiHeight = 15; BrokerageTested = MateraiTradeList[i].Brokerage; }
                    }

                    gfxPage.DrawString($"Materai", font2, XBrushes.Black,
                    new XRect(325, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                    gfxPage.DrawString($"{MateraiPrice:n0}", font2, XBrushes.Black,
                    new XRect(456, y + 2 * LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                }

                long TotalGrossAmount = _TotalGrossBuy - _TotalGrossSell;
                long TotalBrokerageFee = _TotalBrokerageFee;
                long TotalNetAmount = _TotalNetBuy - _TotalNetSell + MateraiPrice;

                bool BuyOrSell = TotalNetAmount > 0;
                string UsOrYou = (BuyOrSell) ? "US" : "YOU";
                string BankAccount = (BuyOrSell) ? CompanyData.BankAccount! : CustomerData.RekeningBank!;
                string BankNo = (BuyOrSell) ? CompanyData.BankNumber! : CustomerData.RekeningNumber!;
                string BankName = (BuyOrSell) ? CompanyData.BankName! : CustomerData.RekeningName!;
                string SignedGrossAmount = (TotalGrossAmount > 0) ? $"{TotalGrossAmount:n0}" : $"({Math.Abs(TotalGrossAmount):n0})";
                string SignedNetAmount = (TotalNetAmount > 0) ? $"{TotalNetAmount:n0}" : $"({Math.Abs(TotalNetAmount):n0})";

                gfxPage.DrawString("Shares must be delivered to us not later then", font2, XBrushes.Black,
                new XRect(25, y, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString(DueDate, font2, XBrushes.Black,
                new XRect(25, y + LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString("Please transfer due amount to:", font2, XBrushes.Black,
                new XRect(25, y + 2 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString(BankAccount, font2, XBrushes.Black,
                new XRect(25, y + 3 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString(BankNo, font2, XBrushes.Black,
                new XRect(25, y + 4 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString($"A/n. {BankName}", font2, XBrushes.Black,
                new XRect(25, y + 5 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString($"For effective value date {DueDate}", font2, XBrushes.Black,
                new XRect(25, y + 6 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString("Penalty 24,00 % per annum from the due will be charged for any delayed payment.", font2, XBrushes.Black,
                new XRect(25, y + 8 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString("This statement is taken to be correct if no error reported within 24 hours.", font2, XBrushes.Black,
                new XRect(25, y + 9 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString("This is a computer generate invoice.", font2, XBrushes.Black,
                new XRect(25, y + 10 * LineHeight, 300, LineHeight), XStringFormats.CenterLeft);

                gfxPage.DrawString("Total Gross Amount", font2, XBrushes.Black,
                new XRect(325, y, 131, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString(SignedGrossAmount, font2, XBrushes.Black,
                new XRect(456, y, 131, LineHeight), XStringFormats.CenterRight);
                gfxPage.DrawString("Total Brokerage Fee", font2, XBrushes.Black,
                new XRect(325, y + LineHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString($"{TotalBrokerageFee:n0}", font2, XBrushes.Black,
                new XRect(456, y + LineHeight, 131, LineHeight), XStringFormats.CenterRight);
                gfxPage.DrawLine(XPens.Black, 325, y + 2.5 * LineHeight + MateraiHeight, 587, y + 2.5 * LineHeight + MateraiHeight);
                gfxPage.DrawString($"DUE AMOUNT TO {UsOrYou}", font2, XBrushes.Black,
                new XRect(325, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterLeft);
                gfxPage.DrawString(SignedNetAmount, font2, XBrushes.Black,
                new XRect(456, y + 3 * LineHeight + MateraiHeight, 131, LineHeight), XStringFormats.CenterRight);
            }

            //Specify file name of the PDF file
            string filename = $"TC-{CustomerTradeList[0].CustomerCode}-{DateTime.Now:yyyy-MM-dd-HH-mm}.pdf";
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

                Label CustomerCode = new();
                CustomerCode.Text = TradeList[row].CustomerCode;
                CustomerCode.BackColor = Color.White;
                CustomerCode.ForeColor = Color.Black;
                CustomerCode.SetBounds(250, 10, 230, 23);

                Label NameLabel = new();
                NameLabel.Text = "Customer Name:";
                NameLabel.SetBounds(10, 40, 230, 20);

                /*System.Windows.Forms.TextBox CustomerName = new();
                CustomerName.Text = tradeList[row].CustomerName;
                CustomerName.SetBounds(250, 40, 230, 20);*/

                System.Windows.Forms.ComboBox CustomerName = new();
                CustomerName.DropDownStyle = ComboBoxStyle.DropDownList;
                List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
                List<string> CustomerNameList = new();
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerNameList.Add(CustomerInfoList[i].CustomerName!); }
                CustomerName.SelectedIndexChanged += CustomerName_SelectedIndexChangedEdit!;
                CustomerName.DataSource = CustomerNameList;
                //Placed here to be able to reference CustomerCode
                void CustomerName_SelectedIndexChangedEdit(object sender, EventArgs e)
                {
                    System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                    UpdateCustomerCode(ComboBox.SelectedIndex, CustomerCode, CustomerInfoList);
                }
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
                    ComboBox_DataSourceChanged(CustomerName, CustomerNameList.FindIndex(a => a.Contains(TradeList[row].CustomerName)));
                    ComboBox_DataSourceChanged(Brokerage, BrokerageCodeList.FindIndex(a => a.Contains(TradeList[row].Brokerage)));
                    ComboBox_DataSourceChanged(Market, Array.IndexOf(Markets, TradeList[row].Market));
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
                    string sCode = CustomerCode.Text;
                    string sName = Convert.ToString(CustomerName.SelectedItem)!;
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
                    decimal _fee = (TradeList[row].BS) ? CustomerInfoList[CustomerName.SelectedIndex].SellFee : CustomerInfoList[CustomerName.SelectedIndex].BuyFee;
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
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        // Method for creating buy and sell forms

        private void InputBox(string prompt, string title, bool BS, bool reopened = false, int _CustomerName = 0, int _Brokerage = 0, int _Market = 0, string _Share = "")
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

            Label CustomerCode = new();
            CustomerCode.BackColor = Color.White;
            CustomerCode.ForeColor = Color.Black;
            CustomerCode.SetBounds(250, 10, 230, 20);

            Label NameLabel = new();
            NameLabel.Text = "Customer Name:";
            NameLabel.SetBounds(10, 40, 230, 20);

            /*System.Windows.Forms.TextBox CustomerName = new();
            CustomerName.SetBounds(250, 40, 230, 20);*/

            System.Windows.Forms.ComboBox CustomerName = new();
            CustomerName.DropDownStyle = ComboBoxStyle.DropDownList;
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<string> CustomerNameList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { CustomerNameList.Add(CustomerInfoList[i].CustomerName!); }
            }
            catch (Exception)
            {
                MessageBox.Show("No Customer Found");
            }

            CustomerName.DataSource = CustomerNameList;
            UpdateCustomerCode(0, CustomerCode, CustomerInfoList);
            CustomerName.SelectedIndexChanged += CustomerName_SelectedIndexChangedEdit!;
            //Placed here to be able to reference CustomerCode
            void CustomerName_SelectedIndexChangedEdit(object sender, EventArgs e)
            {
                System.Windows.Forms.ComboBox ComboBox = (System.Windows.Forms.ComboBox)sender;
                UpdateCustomerCode(ComboBox.SelectedIndex, CustomerCode, CustomerInfoList);
            }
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

            inputBox.AcceptButton = button;

            inputBox.Shown += inputBox_Shown;


            void inputBox_Shown(object? sender, EventArgs e)
            {
                if (reopened)
                {
                    CustomerName.SelectedIndex = _CustomerName;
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
                string sCode = CustomerCode.Text;
                string sName = Convert.ToString(CustomerName.SelectedItem)!;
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
                    MessageBox.Show("An error occurred: " + ex.Message, "Error");
                }

                decimal _fee = (BS) ? CustomerInfoList[CustomerName.SelectedIndex].SellFee : CustomerInfoList[CustomerName.SelectedIndex].BuyFee;
                tradeList.Add(new TradeData(tradeList.Count + 1, BS, sCode, sName, sBrokerage, sMarket, sShareName, sPrice, sQty, _fee));
                WriteAsJson(Paths.TradeData, tradeList);

                RefreshDataGridView();
                if (ConvertJsonToObject<Settings>(Paths.Settings).AutoReopenForms) { InputBox(prompt, title, BS, true, CustomerName.SelectedIndex, Brokerage.SelectedIndex, Market.SelectedIndex, sShareName); }
            }
        }

        //Small methods; most handle events relating to the forms

        static private void UpdateCustomerCode(int i, Label CustomerCode, List<CustomerInfo> CustomerInfoList)
        {
            try { CustomerCode.Text = CustomerInfoList[i].CustomerCode; }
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

        static private List<TradeData> ReindexList(List<TradeData> OrderedList)
        {
            for (int i = 0; i < OrderedList.Count; i++) { OrderedList[i].No = i + 1; }
            return OrderedList;
        }

        static private List<TradeData> ReconcileList()
        {
            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            List<TradeData> ReconciledList = new();
            long qty = 0;
            for (int i = 1; i <= tradeData.Count; i++)
            {
                if (i == tradeData.Count && qty != 0) { TradeData _tradeData = tradeData[i - 1]; _tradeData.Qty += qty; qty = 0; ReconciledList.Add(_tradeData); return ReconciledList; }
                else if (i == tradeData.Count) { ReconciledList.Add(tradeData[i - 1]); return ReconciledList; }
                if (tradeData[i].ShareName == tradeData[i - 1].ShareName && tradeData[i].Price == tradeData[i - 1].Price && tradeData[i].BSString == tradeData[i - 1].BSString) { qty += tradeData[i - 1].Qty; }
                else { TradeData _tradeData = tradeData[i - 1]; _tradeData.Qty += qty; qty = 0; ReconciledList.Add(_tradeData); }
            }
            MessageBox.Show("Reconcile Error");
            return ReconciledList;
        }

        static private string SelectFile(string _InitialDirectory, string _Filter)
        {
            var dlg = new OpenFileDialog()
            {
                InitialDirectory = Path.GetFullPath(_InitialDirectory),
                Filter = _Filter,
                RestoreDirectory = true
            };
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

        private void SaveAndOpenPDF(string path, string filename, PdfDocument document)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            Directory.CreateDirectory(path);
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
                    document.Save($"{path}\\{filename}.pdf");
                }
                catch
                {
                    MessageBox.Show("Error: Unable to save file\nPlease check the PDF Path in the settings menu and try again"); return;
                }
                //Load PDF File for viewing
                Process.Start(new ProcessStartInfo($"{path}\\{filename}.pdf") { UseShellExecute = true });
            }
        }

        //Custom methods to save and read JSON files

        private static void WriteAsJson(string path, object data)
        {
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            Directory.CreateDirectory(path.Remove(index));
            File.WriteAllText(path, JsonConvert.SerializeObject(data));
        }

        static private dynamic ConvertJsonToObject<T>(string path) where T : new()
        {
            T _object = new();
            int index = path.LastIndexOf("\\");
            if (index == -1) { index = path.LastIndexOf("/"); }
            if (index == -1) { index = 0; }
            try { string text = File.ReadAllText(path); if (text == "") { return _object; } _object = JsonConvert.DeserializeObject<T>(text)!; }
            catch (Exception) { Directory.CreateDirectory(path.Remove(index)); File.WriteAllText(path, JsonConvert.SerializeObject(_object)); }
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

        private void DailyReportCompile(string ItemCompiled, bool OpenArchive = false)
        {
            bool QtyOrValue = ItemCompiled == "Qty" ? true : false;
            List<TradeData> tradeData = ConvertJsonToObject<List<TradeData>>(Paths.TradeData);
            if (tradeData.Count < 1 || OpenArchive)
            {
                string path = SelectFile(Paths.Archive, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                tradeData = ConvertJsonToObject<List<TradeData>>(path);
            }
            List<DailyReport> compiledItemList = new();
            PropertyInfo propertyInfo = typeof(TradeData).GetProperty(ItemCompiled)!;
            if (propertyInfo == null) { MessageBox.Show($"Invalid attribute: {ItemCompiled}"); return; }
            //TODO: this is a massive bodge fix ASAP
            List<string> OtherCode = new();

            //Add Customer
            tradeData = SortList(tradeData, "ShareName");
            tradeData = SortList(tradeData, "CustomerCode");
            string Identifier = tradeData[0].CustomerCode;
            string ShareName = tradeData[0].ShareName;
            decimal Fee = 0;
            if (ItemCompiled == "Value") { Fee = tradeData[0].BSString == "Buy" ? FindFee<CustomerInfo>(Identifier, true) : FindFee<CustomerInfo>(Identifier, false); };
            long ItemShownBuy = 0;
            long ItemShownSell = 0;
            if (tradeData[0].BS)
            {
                long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[0])! * (1 - Fee)));
                if (tradeData[0].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                ItemShownSell += temp;
            }
            else
            {
                long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[0])! * (1 + Fee)));
                if (tradeData[0].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                ItemShownBuy += temp;
            }
            string Rekening = FindRekening<CustomerInfo>(Identifier);

            for (int i = 1; i < tradeData.Count; i++)
            {
                if (!QtyOrValue && tradeData[i].BSString != tradeData[i - 1].BSString) { Fee = tradeData[i].BSString == "Buy" ? FindFee<CustomerInfo>(Identifier, true) : FindFee<CustomerInfo>(Identifier, false); }
                if (tradeData[i].CustomerCode == Identifier && (tradeData[i].ShareName == ShareName || !QtyOrValue))
                {
                    if (tradeData[i].BS)
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 - Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownSell += temp;
                    }
                    else
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 + Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownBuy += temp;
                    }
                }
                else
                {
                    compiledItemList.Add(new DailyReport(Identifier, ItemShownBuy, ItemShownSell, Rekening, QtyOrValue, ShareName));
                    OtherCode.Add("continue");
                    Identifier = tradeData[i].CustomerCode;
                    ShareName = tradeData[i].ShareName;
                    if (ItemCompiled == "Value") { Fee = tradeData[i].BSString == "Buy" ? FindFee<CustomerInfo>(Identifier, true) : FindFee<CustomerInfo>(Identifier, false); }
                    if (tradeData[i].BS)
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 - Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownSell = temp; ItemShownBuy = 0;
                    }
                    else
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 + Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownBuy = temp; ItemShownSell = 0;
                    }
                    Rekening = FindRekening<CustomerInfo>(Identifier);
                }
            }
            compiledItemList.Add(new DailyReport(Identifier, ItemShownBuy, ItemShownSell, Rekening, QtyOrValue, ShareName)); //Adds final entry
            OtherCode.Add("continue");

            //Add Brokerage
            tradeData = SortList(tradeData, "ShareName");
            tradeData = SortList(tradeData, "Brokerage");
            Identifier = tradeData[0].Brokerage;
            ShareName = tradeData[0].ShareName;
            if (!QtyOrValue) { Fee = tradeData[0].BSString == "Buy" ? FindFee<BrokerageInfo>(Identifier, true) : FindFee<BrokerageInfo>(Identifier, false); }
            if (tradeData[0].BS)
            {
                long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[0])! * (1 - Fee)));
                if (tradeData[0].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                ItemShownSell = temp; ItemShownBuy = 0;
            }
            else
            {
                long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[0])! * (1 + Fee)));
                if (tradeData[0].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                ItemShownBuy = temp; ItemShownSell = 0;
            }
            Rekening = FindRekening<BrokerageInfo>(Identifier);

            for (int i = 1; i < tradeData.Count; i++)
            {
                if (!QtyOrValue && tradeData[i].BS != tradeData[i - 1].BS) { Fee = tradeData[i].BSString == "Buy" ? FindFee<BrokerageInfo>(Identifier, true) : FindFee<BrokerageInfo>(Identifier, false); }
                if (tradeData[i].Brokerage == Identifier && (tradeData[i].ShareName == ShareName || !QtyOrValue))
                {
                    if (tradeData[i].BS)
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 - Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownSell += temp;
                    }
                    else
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 + Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownBuy += temp;
                    }
                }
                else
                {
                    if (Identifier.Length < 5 && ItemShownBuy >= 10000000 && !QtyOrValue) { ItemShownBuy += 10000; }
                    compiledItemList.Add(new DailyReport(Identifier, ItemShownBuy, ItemShownSell, Rekening, QtyOrValue, ShareName));
                    OtherCode.Add(tradeData[i - 1].CustomerCode);
                    Identifier = tradeData[i].Brokerage;
                    ShareName = tradeData[i].ShareName;
                    if (ItemCompiled == "Value") { Fee = tradeData[i].BSString == "Buy" ? FindFee<BrokerageInfo>(Identifier, true) : FindFee<BrokerageInfo>(Identifier, false); }
                    if (tradeData[i].BS)
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 - Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownSell = temp; ItemShownBuy = 0;
                    }
                    else
                    {
                        long temp = Convert.ToInt64(Math.Round((long)propertyInfo.GetValue(tradeData[i])! * (1 + Fee)));
                        if (tradeData[i].Market == "Negosiasi" && QtyOrValue) { temp /= 100; }
                        ItemShownBuy = temp; ItemShownSell = 0;
                    }
                    Rekening = FindRekening<BrokerageInfo>(Identifier);
                }
            }
            if (Identifier.Length < 5 && ItemShownBuy >= 10000000 && !QtyOrValue) { ItemShownBuy += 10000; }
            compiledItemList.Add(new DailyReport(Identifier, ItemShownBuy, ItemShownSell, Rekening, QtyOrValue, ShareName)); //Adds final entry
            OtherCode.Add(tradeData[tradeData.Count - 1].CustomerCode);

            string title = QtyOrValue ? "Create Daily Report (Stock)" : "Create Daily Report (Cashflow)";
            DateTime[]? Dates = AskForDate(title);

            if (Dates == null) { return; }

            string sign = QtyOrValue ? "Q" : "V";
            SaveDailyReportData(Paths.DailyReportBack, compiledItemList, Dates[0], Dates[1], sign);
            CreateDailyReportPDF(compiledItemList, "Back End", QtyOrValue, Dates[0], Dates[1]);
            if (QtyOrValue) { SavePersonelTracker(compiledItemList, OtherCode); }
        }

        void ShowDailyReportForm()
        {
            DataGridViewTextBoxColumn _Code = new();
            _Code.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _Code.DataPropertyName = "Identifier";
            _Code.FillWeight = 2F;
            _Code.HeaderText = "Code";
            _Code.MinimumWidth = 6;
            _Code.Name = "_Code";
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
            DataGridViewTextBoxColumn _BankDetails = new();
            _BankDetails.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _BankDetails.DataPropertyName = "Rekening";
            _BankDetails.FillWeight = 10F;
            _BankDetails.HeaderText = "Bank Details";
            _BankDetails.MinimumWidth = 6;
            _BankDetails.Name = "_BankDetails";

            Form DailyReportForm = new()
            {
                Text = "Front Daily Form",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                KeyPreview = true,
                Width = 710,
                Height = 570,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label TransactionDateLabel = new();
            TransactionDateLabel.Text = "Transaction Date";
            TransactionDateLabel.SetBounds(10, 10, 230, 20);

            DateTimePicker TransactionDate = new();
            TransactionDate.Value = DateTime.Today;
            TransactionDate.SetBounds(250, 10, 230, 20);

            Label DueDateLabel = new();
            DueDateLabel.Text = "Due Date";
            DueDateLabel.SetBounds(10, 40, 230, 20);

            DateTimePicker DueDate = new();
            DueDate.Value = DateTime.Today.AddDays(2);
            if (DueDate.Value.DayOfWeek == DayOfWeek.Saturday || DueDate.Value.DayOfWeek == DayOfWeek.Sunday) { DueDate.Value = DueDate.Value.AddDays(2); }
            DueDate.SetBounds(250, 40, 230, 20);

            Label CodeLabel = new();
            CodeLabel.Text = "Code:";
            CodeLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.ComboBox Code = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> PersonelList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { PersonelList.Add(CustomerInfoList[i].CustomerCode!); }
                for (int i = 0; i < BrokerageInfoList.Count; i++) { PersonelList.Add(BrokerageInfoList[i].BrokerageCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("Data Not Found");
            }
            Code.DataSource = PersonelList;
            Code.DropDownStyle = ComboBoxStyle.DropDownList;
            Code.SetBounds(250, 70, 230, 20);

            Label GrossBuyLabel = new();
            GrossBuyLabel.Text = "Gross Value Buy:";
            GrossBuyLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox GrossBuy = new();
            GrossBuy.SetBounds(250, 100, 230, 20);

            Label GrossSellLabel = new();
            GrossSellLabel.Text = "Gross Value Sell:";
            GrossSellLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox GrossSell = new();
            GrossSell.SetBounds(250, 130, 230, 20);

            DataGridView gridView = new();
            gridView.Columns.AddRange(new DataGridViewColumn[] { _Code, _GrossBuy, _GrossSell, _BankDetails });
            gridView.RowHeadersVisible = false;
            gridView.RowTemplate.Height = 20;
            gridView.AutoGenerateColumns = false;
            gridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            gridView.SetBounds(10, 160, 670, 300);

            System.Windows.Forms.Button add = new();
            add.Text = "Add";
            add.SetBounds(90, 480, 0, 0);

            System.Windows.Forms.Button clear = new();
            clear.Text = "Clear";
            clear.SetBounds(90, 480, 210, 30);

            System.Windows.Forms.Button Load = new();
            Load.Text = "Load";
            Load.DialogResult = DialogResult.OK;
            Load.SetBounds(380, 480, 210, 30);

            List<DailyReport> dailyReportList = new();

            //Events
            DailyReportForm.KeyDown += CloseWhenEscaped;
            GrossBuy.TextChanged += UpdateLocaleString;
            GrossSell.TextChanged += UpdateLocaleString;
            gridView.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex < 0) { return; }
                dailyReportList = EditDailyReport(s!, e, dailyReportList);
                gridView.DataSource = null;
                gridView.DataSource = dailyReportList;
                SaveDailyReportData(Paths.DailyReportFront, dailyReportList, TransactionDate.Value, DueDate.Value, "F");
            };
            add.Click += (s, e) =>
            {
                long grossBuy = (GrossBuy.Text != "") ? Convert.ToInt64(GrossBuy.Text.Replace(",", "")) : 0;
                long grossSell = (GrossSell.Text != "") ? Convert.ToInt64(GrossSell.Text.Replace(",", "")) : 0;
                string Rekening = FindRekening<BrokerageInfo>(Code.SelectedItem.ToString()!);
                bool QtyOrValue = false;
                if (Code.SelectedIndex < CustomerInfoList.Count) { Rekening = FindRekening<CustomerInfo>(Code.SelectedItem.ToString()!); QtyOrValue = true; }
                dailyReportList.Add(new DailyReport(Code.SelectedItem.ToString()!, Convert.ToInt64(GrossBuy.Text.Replace(",", "")), Convert.ToInt64(GrossSell.Text.Replace(",", "")), Rekening, QtyOrValue));
                SaveDailyReportData(Paths.DailyReportFront, dailyReportList, TransactionDate.Value, DueDate.Value, "F");
                GrossBuy.Text = "";
                GrossSell.Text = "";
                GrossBuy.Focus();
                gridView.DataSource = null;
                gridView.DataSource = dailyReportList;
            };
            clear.Click += (s, e) =>
            {
                dailyReportList.Clear();
                gridView.DataSource = null;
                gridView.DataSource = dailyReportList;
            };
            Load.Click += (s, e) =>
            {
                string path = SelectFile(Paths.DailyReportFront, "Json Files (*.json) | *.json");
                if (path == "") { return; }
                DailyReportCollection DailyReports = ConvertJsonToObject<DailyReportCollection>(path);
                TransactionDate.Value = DailyReports.TransactionDate;
                DueDate.Value = DailyReports.DueDate;
                gridView.DataSource = DailyReports.DailyReports;
                dailyReportList = DailyReports.DailyReports!;
            };

            DailyReportForm.Controls.Add(TransactionDateLabel);
            DailyReportForm.Controls.Add(TransactionDate);
            DailyReportForm.Controls.Add(DueDateLabel);
            DailyReportForm.Controls.Add(DueDate);
            DailyReportForm.Controls.Add(CodeLabel);
            DailyReportForm.Controls.Add(Code);
            DailyReportForm.Controls.Add(GrossBuyLabel);
            DailyReportForm.Controls.Add(GrossBuy);
            DailyReportForm.Controls.Add(GrossSellLabel);
            DailyReportForm.Controls.Add(GrossSell);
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
                Height = 215,
                Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
                ForeColor = Color.Black,
                MaximizeBox = false
            };

            Label CodeLabel = new();
            CodeLabel.Text = "Code:";
            CodeLabel.SetBounds(10, 10, 230, 20);

            System.Windows.Forms.ComboBox Code = new();
            List<CustomerInfo> CustomerInfoList = ConvertJsonToObject<List<CustomerInfo>>(Paths.CustomerData);
            List<BrokerageInfo> BrokerageInfoList = ConvertJsonToObject<List<BrokerageInfo>>(Paths.BrokerageData);
            List<string> PersonelList = new();
            try
            {
                for (int i = 0; i < CustomerInfoList.Count; i++) { PersonelList.Add(CustomerInfoList[i].CustomerCode!); }
                for (int i = 0; i < BrokerageInfoList.Count; i++) { PersonelList.Add(BrokerageInfoList[i].BrokerageCode!); }
            }
            catch (Exception)
            {
                MessageBox.Show("Data Not Found");
            }
            Code.DataSource = PersonelList;
            Code.DropDownStyle = ComboBoxStyle.DropDownList;
            Code.SetBounds(250, 10, 230, 20);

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

            System.Windows.Forms.Button edit = new();
            edit.Text = "OK";
            edit.DialogResult = DialogResult.OK;
            edit.SetBounds(100, 115, 105, 40);

            System.Windows.Forms.Button delete = new();
            delete.Text = "DELETE";
            delete.DialogResult = DialogResult.No;
            delete.SetBounds(305, 115, 105, 40);

            DailyReportEdit.Controls.Add(CodeLabel);
            DailyReportEdit.Controls.Add(Code);
            DailyReportEdit.Controls.Add(GrossBuyLabel);
            DailyReportEdit.Controls.Add(GrossBuy);
            DailyReportEdit.Controls.Add(GrossSellLabel);
            DailyReportEdit.Controls.Add(GrossSell);
            DailyReportEdit.Controls.Add(edit);
            DailyReportEdit.Controls.Add(delete);

            int index = PersonelList.FindIndex(a => a.Contains(DailyReportList[e.RowIndex].Identifier));
            index = index < 0 ? 0 : index;

            GrossBuy.TextChanged += UpdateLocaleString;
            GrossSell.TextChanged += UpdateLocaleString;
            DailyReportEdit.Shown += (s, ev) => { Code.SelectedIndex = index; };
            DailyReportEdit.KeyDown += CloseWhenEscaped;

            DialogResult result = DailyReportEdit.ShowDialog();

            if (result == DialogResult.OK)
            {
                string Rekening = FindRekening<BrokerageInfo>(Code.SelectedItem.ToString()!);
                bool QtyOrValue = false;
                if (Code.SelectedIndex < CustomerInfoList.Count) { Rekening = FindRekening<CustomerInfo>(Code.SelectedItem.ToString()!); QtyOrValue = true; }
                DailyReportList[e.RowIndex] = new DailyReport(Code.SelectedItem.ToString()!, Convert.ToInt64(GrossBuy.Text.Replace(",", "")), Convert.ToInt64(GrossSell.Text.Replace(",", "")), Rekening, QtyOrValue);
                return DailyReportList;
            }

            else if (result == DialogResult.No)
            {
                DailyReportList.RemoveAt(e.RowIndex);
                return DailyReportList;
            }

            return DailyReportList;
        }

        static private void SaveDailyReportData(string Path, List<DailyReport> DailyReportList, DateTime transactionDate, DateTime dueDate, string sign)
        {
            DailyReportCollection dailyReportCollection = new()
            {
                TransactionDate = transactionDate,
                DueDate = dueDate,
                DailyReports = DailyReportList
            };
            WriteAsJson($"{Path}/{sign}-{transactionDate.ToString("dd-MM-yyyy")}.json", dailyReportCollection);
        }

        static private void SavePersonelTracker(List<DailyReport> DailyReportList, List<string> OtherCode)
        {
            List<PersonelTracker> PersonelTrackerList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);
            for (int i = 0; i < DailyReportList.Count; i++)
            {
                if (OtherCode[i] == "continue") { continue; }
                int j = PersonelTrackerList.FindIndex(a => a.ShareName == DailyReportList[i].ShareName && a.BrokerageCode == DailyReportList[i].Identifier);
                if (j == -1)
                {
                    bool isCustomer = IsCustomer(DailyReportList[i].Identifier);
                    PersonelTracker personel = new()
                    {
                        CustomerCode = OtherCode[i],
                        BrokerageCode = DailyReportList[i].Identifier,
                        ShareName = DailyReportList[i].ShareName,
                        Stock = DailyReportList[i].GrossBuy - DailyReportList[i].GrossSell
                    };
                    PersonelTrackerList.Add(personel);
                }
                else
                {
                    PersonelTrackerList[j].Stock += DailyReportList[i].GrossBuy - DailyReportList[i].GrossSell;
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
            _Stock.HeaderText = "Stock";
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
            dataGridView.RowTemplate.Height = 20;
            dataGridView.AutoGenerateColumns = false;
            dataGridView.EditMode = DataGridViewEditMode.EditProgrammatically;
            dataGridView.SetBounds(10, 10, 470, 430);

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

            Form DailyReportEdit = new()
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
            CustomerCodeLabel.Text = "Code:";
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
            CodeLabel.Text = "Code:";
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
            DailyReportEdit.AcceptButton = add;
            add.DialogResult = DialogResult.OK;
            add.SetBounds(200, 145, 110, 40);

            DailyReportEdit.Controls.Add(CustomerCodeLabel);
            DailyReportEdit.Controls.Add(CustomerCode);
            DailyReportEdit.Controls.Add(CodeLabel);
            DailyReportEdit.Controls.Add(Code);
            DailyReportEdit.Controls.Add(ShareNameLabel);
            DailyReportEdit.Controls.Add(ShareName);
            DailyReportEdit.Controls.Add(StockLabel);
            DailyReportEdit.Controls.Add(Stock);
            DailyReportEdit.Controls.Add(add);

            DailyReportEdit.KeyDown += CloseWhenEscaped;
            Stock.TextChanged += UpdateLocaleString;

            DialogResult result = DailyReportEdit.ShowDialog();
            if (result == DialogResult.OK)
            {
                PersonelTrackers.Add(new PersonelTracker()
                {
                    CustomerCode = CustomerCode.SelectedItem.ToString(),
                    BrokerageCode = Code.SelectedItem.ToString(),
                    ShareName = ShareName.Text,
                    Stock = Convert.ToInt64(Stock.Text!.Replace(",", ""))
                });
                WriteAsJson(Paths.PersonelTracker, PersonelTrackers);
                dataGridView.DataSource = null;
                dataGridView.DataSource = PersonelTrackers;

            }
        }

        private void EditPersonelTracker(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) { return; }
            DataGridView dataGridView = (DataGridView)sender;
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
            CustomerCodeLabel.Text = "Code:";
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
            CodeLabel.Text = "Code:";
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

            DailyReportEdit.Controls.Add(CodeLabel);
            DailyReportEdit.Controls.Add(Code);
            DailyReportEdit.Controls.Add(ShareNameLabel);
            DailyReportEdit.Controls.Add(ShareName);
            DailyReportEdit.Controls.Add(StockLabel);
            DailyReportEdit.Controls.Add(Stock);
            DailyReportEdit.Controls.Add(edit);
            DailyReportEdit.Controls.Add(delete);

            int index;
            if (TrackerInfo.BrokerageCode == null) { index = 0; }
            else
            {
                index = BrokerageList.FindIndex(a => a.Contains(TrackerInfo.BrokerageCode!));
                index = index < 0 ? 0 : index;
            }

            DailyReportEdit.Load += (s, e) => { Code.SelectedIndex = index; };
            DailyReportEdit.KeyDown += CloseWhenEscaped;
            Stock.TextChanged += UpdateLocaleString;

            DialogResult result = DailyReportEdit.ShowDialog();
            if (result == DialogResult.OK)
            {
                PersonelTrackers[e.RowIndex] = new PersonelTracker() { BrokerageCode = Code.SelectedItem.ToString(), ShareName = ShareName.Text, Stock = Convert.ToInt64(Stock.Text!.Replace(",", "")) };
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

        private void CreateDailyReportPDF(List<DailyReport> DailyReportList, string title, bool QtyOrValue = true, DateTime TransactionDate = new DateTime(), DateTime DueDate = new DateTime())
        {
            if (TransactionDate == new DateTime())
            {
                TransactionDate = DateTime.Today;
                DueDate = TransactionDate.AddDays(2);
                if (DueDate.DayOfWeek == DayOfWeek.Saturday || DueDate.DayOfWeek == DayOfWeek.Saturday) { DueDate.AddDays(2); }
            }
            string ItemCompiled = QtyOrValue ? "Quantity (Lot)" : "Cashflow";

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

            string header = (QtyOrValue) ? "Transaction Daily Report [Quantity (Lot)]" : "Transaction Daily Report [Cashflow]";

            gfx.DrawString("AAAAAA", font3, XBrushes.Black, new XRect(25, 731, 200, 40), XStringFormats.CenterLeft);

            gfx.DrawString(title, font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
            gfx.DrawString(header, font3, XBrushes.Black, new XRect(25, 65, 562, 40), XStringFormats.CenterLeft);

            gfx.DrawString("Transaction Date", font3, XBrushes.Black, new XRect(25, 125, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {TransactionDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 125, 412, 40), XStringFormats.CenterLeft);
            gfx.DrawString("Due Date", font3, XBrushes.Black, new XRect(25, 165, 200, 40), XStringFormats.CenterLeft);
            gfx.DrawString($": {DueDate.ToString("dd-MMM-yyy")}", font3, XBrushes.Black, new XRect(225, 165, 412, 40), XStringFormats.CenterLeft);

            if (QtyOrValue) { DrawGridHeader(210, 25, 75, 125, 235, 345, 455); DrawGridBody(225, 25, 75, 125, gfx, 235, 345, 455); }
            else { DrawGridHeader(210, 25, 75, 250); DrawGridBody(225, 25, 75, 250, gfx); }

            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            SaveAndOpenPDF(settings.PdfPath + "/DailyReport", $"\\{title}-{ItemCompiled}-{TransactionDate.ToString("dd-MMM-yyy")}", document);

            void DrawGridHeader(int y, int a, int b, int c, int d = 0, int e = 0, int f = 0)
            {
                if (QtyOrValue)
                {
                    gfx.DrawString("Code", font1, XBrushes.Black, new XRect(a, y, b - a, 15), XStringFormats.Center);
                    gfx.DrawString("Share", font1, XBrushes.Black, new XRect(b, y, c - b, 15), XStringFormats.Center);
                    gfx.DrawString("Initial Stock", font1, XBrushes.Black, new XRect(c, y, d - c - 10, 15), XStringFormats.Center);
                    gfx.DrawString("Quantity Buy (Lot)", font1, XBrushes.Black, new XRect(d, y, e - d - 10, 15), XStringFormats.Center);
                    gfx.DrawString("Quantity Sell (Lot)", font1, XBrushes.Black, new XRect(e, y, f - e - 10, 15), XStringFormats.Center);
                    gfx.DrawString("Current Stock", font1, XBrushes.Black, new XRect(f, y, 587 - f - 10, 15), XStringFormats.Center);
                    gfx.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);
                }
                else
                {
                    gfx.DrawString("Code", font1, XBrushes.Black, new XRect(a, y, b - a, 15), XStringFormats.Center);
                    gfx.DrawString("NetTransaction", font1, XBrushes.Black, new XRect(b, y, c - b - 10, 15), XStringFormats.Center);
                    gfx.DrawString("Bank Details", font1, XBrushes.Black, new XRect(c, y, 587 - c, 15), XStringFormats.Center);
                    gfx.DrawLine(XPens.Black, 25, y + 15, 587, y + 15);
                }
            }

            void DrawGridBody(int y, int a, int b, int c, XGraphics gfxPage, int d = 0, int e = 0, int f = 0, int j = 0)
            {
                if (QtyOrValue)
                {
                    List<PersonelTracker> personelTrackerList = ConvertJsonToObject<List<PersonelTracker>>(Paths.PersonelTracker);
                    DailyReport? dailyReport = new("", 0, 0, "", false);
                    personelTrackerList = personelTrackerList.OrderBy(a => a.CustomerCode).ThenBy(a => a.BrokerageCode).ToList();
                    for (int i = j; i < personelTrackerList.Count; i++)
                    {
                        if (i == 0 || personelTrackerList[i].CustomerCode != personelTrackerList[i - 1].CustomerCode)
                        {
                            dailyReport = DailyReportList.Find(a => a.Identifier == personelTrackerList[i].CustomerCode);
                            if (dailyReport == null) { dailyReport = new("", 0, 0, "", false); }
                            long stockCustomer = 0;
                            long buyCustomer = dailyReport.GrossBuy;
                            long sellCustomer = dailyReport.GrossSell;
                            bool promptbreak = false;
                            for (int k = 0; k < personelTrackerList.Count; k++)
                            {
                                if (personelTrackerList[k].CustomerCode == personelTrackerList[i].CustomerCode) { stockCustomer += personelTrackerList[k].Stock; promptbreak = true; }
                                else if (promptbreak) { promptbreak = false; break; }
                            }

                            gfxPage.DrawString(personelTrackerList[i].CustomerCode, font2, XBrushes.Black, new XRect(a + 10, y, b - a, 15), XStringFormats.CenterLeft);
                            gfx.DrawString(personelTrackerList[i].ShareName, font2, XBrushes.Black, new XRect(b, y, c - b, 15), XStringFormats.Center);
                            gfxPage.DrawString($"{stockCustomer:n0}", font2, XBrushes.Black, new XRect(c, y, d - c, 15), XStringFormats.CenterRight);
                            gfxPage.DrawString($"{dailyReport.GrossBuy:n0}", font2, XBrushes.Black, new XRect(d, y, e - d - 10, 15), XStringFormats.CenterRight);
                            gfxPage.DrawString($"{dailyReport.GrossSell:n0}", font2, XBrushes.Black, new XRect(e, y, f - e - 10, 15), XStringFormats.CenterRight);
                            gfxPage.DrawString($"{dailyReport.GrossBuy - dailyReport.GrossSell + stockCustomer:n0}", font2, XBrushes.Black, new XRect(f, y, 587 - f - 10, 15), XStringFormats.CenterRight);
                            y += 15;
                            gfx.DrawLine(XPens.Black, 25, y, 587, y);
                        }

                        dailyReport = DailyReportList.Find(a => a.Identifier == personelTrackerList[i].BrokerageCode);
                        if (dailyReport == null) { dailyReport = new("", 0, 0, "", false); }

                        gfxPage.DrawString(personelTrackerList[i].BrokerageCode, font2, XBrushes.Black, new XRect(a + 10, y, b - a, 15), XStringFormats.CenterLeft);
                        gfx.DrawString(personelTrackerList[i].ShareName, font2, XBrushes.Black, new XRect(b, y, c - b, 15), XStringFormats.Center);
                        gfxPage.DrawString($"{personelTrackerList[i].Stock:n0}", font2, XBrushes.Black, new XRect(c, y, d - c, 15), XStringFormats.CenterRight);
                        gfxPage.DrawString($"{dailyReport.GrossBuy:n0}", font2, XBrushes.Black, new XRect(d, y, e - d - 10, 15), XStringFormats.CenterRight);
                        gfxPage.DrawString($"{dailyReport.GrossSell:n0}", font2, XBrushes.Black, new XRect(e, y, f - e - 10, 15), XStringFormats.CenterRight);
                        gfxPage.DrawString($"{dailyReport.GrossBuy - dailyReport.GrossSell + personelTrackerList[i].Stock:n0}", font2, XBrushes.Black, new XRect(f, y, 587 - f - 10, 15), XStringFormats.CenterRight);
                        y += 15;
                        gfx.DrawLine(XPens.Black, 25, y, 587, y);
                        if (y > 674) { DrawNewPage(a, b, c, d, e, f, i + 1); return; }
                    }
                }

                else
                {
                    for (int i = j; i < DailyReportList.Count; i++)
                    {
                        CompanyData companyData = ConvertJsonToObject<CompanyData>(Paths.CompanyData);
                        long NetValue = DailyReportList[i].GrossBuy - DailyReportList[i].GrossSell;
                        NetValue *= IsCustomer(DailyReportList[i].Identifier) ? 1 : -1;
                        string FormattedNetValue = NetValue < 0 ? $"({Math.Abs(NetValue):n0})" : $"{NetValue:n0}";
                        string Rekening = NetValue < 0 ? DailyReportList[i].Rekening : $"{companyData.BankAccount}: {companyData.BankNumber} A/N: {companyData.BankName}";

                        gfxPage.DrawString(DailyReportList[i].Identifier, font2, XBrushes.Black, new XRect(a + 10, y, b - a, 15), XStringFormats.CenterLeft);
                        gfxPage.DrawString(FormattedNetValue, font2, XBrushes.Black, new XRect(b, y, c - b - 10, 15), XStringFormats.CenterRight);
                        gfxPage.DrawString(Rekening, font2, XBrushes.Black, new XRect(c, y, 587 - c, 15), XStringFormats.CenterLeft);
                        y += 15;
                        gfx.DrawLine(XPens.Black, 25, y, 587, y);
                        if (y > 674) { DrawNewPage(a, b, c, d, e, f, i + 1); return; }
                    }
                    DrawTotal(y, a, b, c);
                }
            }

            void DrawNewPage(int a, int b, int c, int d, int e, int f, int j)
            {
                PdfPage NewPage = document.AddPage();
                XGraphics NewGfx = XGraphics.FromPdfPage(NewPage);
                DrawGridBody(25, a, b, c, NewGfx, d, e, f, j);
            }

            void DrawTotal(int y, int a, int b, int c)
            {
                long NetCashFlow = 0;
                for (int i = 0; i < DailyReportList.Count; i++)
                {
                    long temp = DailyReportList[i].GrossBuy - DailyReportList[i].GrossSell;
                    temp *= IsCustomer(DailyReportList[i].Identifier) ? 1 : -1;
                    NetCashFlow += temp;
                }
                gfx.DrawString("Net Cashflow", font1, XBrushes.Black, new XRect(a, y, b - a, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{NetCashFlow:n0}", font2, XBrushes.Black, new XRect(b, y, c - b - 10, 15), XStringFormats.CenterRight);
                return;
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

        static decimal FindFee<T>(string Identifier, bool BuyOrSell) where T : PersonelInfo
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
                    decimal result = BuyOrSell ? PersonelData[i].BuyFee / 100 : PersonelData[i].SellFee / 100;
                    return result;
                }
            }

            return 0;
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
            string[] DailyReportPaths = { };
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(Paths.DailyReportFront)); }
            catch { MessageBox.Show("Data not found"); return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportFront}/F-{PeriodStart.ToString("dd-MMM-yyy")}-Front.json");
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
                    int index = CompiledReports.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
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
                    long rebate = FindRebate(CompiledReports[i].Identifier, false);
                    if (rebate == -1) { continue; }
                    long ThisRebate = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * rebate);
                    TotalRebate += ThisRebate;
                    if (y > 680) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].Identifier, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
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
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
            }
        }

        private void CreateFrontRewardPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = { };
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(Paths.DailyReportFront)); }
            catch { MessageBox.Show("Data not found"); return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportFront}/F-{PeriodStart.ToString("dd-MMM-yyy")}-Front.json");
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
                    int index = CompiledReports.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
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
                    int index = BrokerageList.FindIndex(a => a.BrokerageCode == CompiledReports[i].Identifier);
                    if (index >= 0) { reward = BrokerageList[index].Reward; accName = BrokerageList[index].AccountName!; }
                    ThisReward = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * reward);
                    TotalRebate += ThisReward;
                    if (y > 680) { NewPage(); }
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
                y = 25;
            }
        }

        private void CreateBackRebateClientPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = { };
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(Paths.DailyReportBack), "V*"); }
            catch { MessageBox.Show("Data not found"); return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/F-{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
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
                    int index = CompiledReports.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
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
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    long rebate = FindRebate(CompiledReports[i].Identifier, true);
                    if (rebate == -1) { continue; }
                    long ThisRebate = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * rebate);
                    TotalRebate += ThisRebate;
                    if (y > 680) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].Identifier, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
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
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
            }
        }

        private void CreateBackRebateBrokeragePDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = { };
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(Paths.DailyReportBack), "V*"); }
            catch { MessageBox.Show("Data not found"); return; }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/F-{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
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
                    int index = CompiledReports.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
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
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    long rebate = FindRebate(CompiledReports[i].Identifier, false);
                    if (rebate == -1) { continue; }
                    long ThisRebate = Convert.ToInt64(Convert.ToDecimal(CompiledReports[i].GrossBuy + CompiledReports[i].GrossSell) / 1000000000 * rebate);
                    TotalRebate += ThisRebate;
                    if (y > 680) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].Identifier, font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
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
                gfx.DrawString($"{TotalRebate:n0}", font1, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
            }
        }

        private void CreateBackCashflowPDF(DateTime PeriodStart, DateTime PeriodEnd)
        {
            string[] DailyReportPaths = { };
            try { DailyReportPaths = Directory.GetFiles(Path.GetFullPath(Paths.DailyReportBack), "V*"); }
            catch { MessageBox.Show("Data not found"); }
            MonthlyReport monthlyReport = CreateMonthlyReport(DailyReportPaths, PeriodStart, PeriodEnd, $"{Paths.MonthlyReportBack}/F-{PeriodStart.ToString("dd-MMM-yyy")}-Back.json");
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

            gfx.DrawString("Back End (I2)", font3, XBrushes.Black, new XRect(25, 25, 562, 40), XStringFormats.CenterLeft);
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
                if (y > 675) { NewPage(); }
                gfx.DrawString($"Transaction Date: {dailyReportCollections[i].TransactionDate.ToString("dd MMM yyy")}", font1, XBrushes.Black, new XRect(25, y, 562, 15), XStringFormats.CenterLeft);
                y += 15;
                DrawGridHeader();
                DrawGridBody(i);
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

            void DrawGridBody(int i)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    bool CustomerOrBrokerage = IsCustomer(DailyReports[j].Identifier);
                    long NetTransaction = DailyReports[j].GrossBuy - DailyReports[j].GrossSell;
                    NetTransaction *= CustomerOrBrokerage ? 1 : -1;
                    string NetTransactionAsString = NetTransaction < 0 ? $"({Math.Abs(NetTransaction):n0})" : $"{NetTransaction:n0}";
                    if (y > 690) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(DailyReports[j].Identifier, font2, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString(NetTransactionAsString, font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
                    SubTotal += NetTransaction;
                    y += 15;
                }
            }

            void DrawSubTotal(int i)
            {
                if (y > 690) { NewPage(); }
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Subtotal", font1, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{SubTotal:n0}", font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
                GrandTotal += SubTotal;
                SubTotal = 0;
                y += 15;
            }

            void DrawGrandTotal()
            {
                if (y > 690) { NewPage(); }
                gfx.DrawLine(XPens.Black, 25, y, 587, y);
                gfx.DrawString("Grand Total", font2, XBrushes.Black, new XRect(35, y, 75, 15), XStringFormats.CenterLeft);
                gfx.DrawString($"{GrandTotal:n0}", font2, XBrushes.Black, new XRect(110, y, 467, 15), XStringFormats.CenterRight);
            }

            void NewPage()
            {
                page = pdf.AddPage();
                gfx = XGraphics.FromPdfPage(page);
                y = 25;
            }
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
                Text = "Create Transaction Summary (Reward)",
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
            CodeLabel.Text = "Period start:";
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
            PeriodStartLabel.Text = "Period end:";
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

            gfx.DrawString("Front End (R2)", font3, XBrushes.Black, new XRect(25, 25, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Trading Summary Client", font3, XBrushes.Black, new XRect(25, 50, 562, 25), XStringFormats.CenterLeft);
            gfx.DrawString("Brokerage Code", font3, XBrushes.Black, new XRect(25, 75, 175, 25), XStringFormats.CenterLeft);
            gfx.DrawString(": " + Identifier, font3, XBrushes.Black, new XRect(200, 75, 387, 25), XStringFormats.CenterLeft);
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
                List<DailyReport> TempDaily = new();
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    if (DailyReports[j].Identifier != Identifier) { continue; }
                    int index = TempDaily.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
                    if (index == -1)
                    {
                        TempDaily.Add(DailyReports[j]);
                    }
                    else
                    {
                        TempDaily[index].GrossBuy += DailyReports[j].GrossBuy;
                        TempDaily[index].GrossSell += DailyReports[j].GrossSell;
                    }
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
                    TempNet = Convert.ToInt64(Math.Round(CompiledReports[i].DailyReports![0].GrossBuy * (1 + BuyFee) - CompiledReports[i].DailyReports![0].GrossSell * (1 - SellFee)));
                    TotalGross += TempGross;
                    TotalNet += TempNet;
                    string NetAsString = TempNet < 0 ? $"({Math.Abs(TempNet):n0})" : $"{TempNet:n0}";

                    if (y > 680) { NewPage(); }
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
            for (int i = 0; i < dailyReportCollections.Count; i++)
            {
                List<DailyReport> DailyReports = dailyReportCollections[i].DailyReports!;
                List<DailyReport> TempDaily = new();
                for (int j = 0; j < DailyReports.Count; j++)
                {
                    if (DailyReports[j].Identifier != Identifier) { continue; }
                    int index = TempDaily.FindIndex(a => a.Identifier == DailyReports[j].Identifier);
                    if (index == -1)
                    {
                        TempDaily.Add(DailyReports[j]);
                    }
                    else
                    {
                        TempDaily[index].GrossBuy += DailyReports[j].GrossBuy;
                        TempDaily[index].GrossSell += DailyReports[j].GrossSell;
                    }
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
                long TempBuy;
                long TempSell;
                long TempGross;
                long TempNet;
                for (int i = 0; i < CompiledReports.Count; i++)
                {
                    decimal BuyFee = FindFee<CustomerInfo>(Identifier, true);
                    decimal SellFee = FindFee<CustomerInfo>(Identifier, false);
                    TempBuy = Convert.ToInt64(Math.Round(CompiledReports[i].DailyReports![0].GrossBuy / (1 + BuyFee)));
                    TempSell = Convert.ToInt64(Math.Round(CompiledReports[i].DailyReports![0].GrossSell / (1 - SellFee)));
                    TempGross = TempBuy + TempSell;
                    TempNet = CompiledReports[i].DailyReports![0].GrossBuy - CompiledReports[i].DailyReports![0].GrossSell;
                    TotalBuy += TempBuy;
                    TotalSell += TempSell;
                    TotalGross += TempGross;
                    TotalNet += TempNet;
                    string NetAsString = TempNet < 0 ? $"({Math.Abs(TempNet):n0})" : $"{TempNet:n0}";

                    if (y > 680) { NewPage(); }
                    gfx.DrawLine(XPens.Black, 25, y, 587, y);
                    gfx.DrawString(CompiledReports[i].TransactionDate.ToString("dd/MM/yy"), font2, XBrushes.Black, new XRect(25, y, 75, 15), XStringFormats.CenterLeft);
                    gfx.DrawString($"{TempBuy:n0}", font2, XBrushes.Black, new XRect(100, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{TempSell:n0}", font2, XBrushes.Black, new XRect(225, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString($"{TempGross:n0}", font2, XBrushes.Black, new XRect(350, y, 125, 15), XStringFormats.CenterRight);
                    gfx.DrawString(NetAsString, font2, XBrushes.Black, new XRect(475, y, 112, 15), XStringFormats.CenterRight);
                    y += 15;
                }
            }

            void DrawTotal()
            {
                string NetAsString = TotalNet < 0 ? $"({Math.Abs(TotalNet):n0})" : $"{TotalNet:n0}";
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
                y = 25;
            }
        }
    }

    //Classes used to organize data

    public class TradeData
    {
        //BS = 0 means buy, BS = 1 means sell
        public int No { get; set; }
        public bool BS;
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
        public string CustomerName;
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
            Value = (Market == "Negosiasi") ? nPrice * nQty : nPrice * nQty * 100;
            Fee = Convert.ToInt64(Math.Round(Convert.ToDecimal(Value) * _fee / 100));
            PriceAsString = $"{Price.ToString("#,##0")}";
            QtyAsString = (Market == "Negosiasi") ? $"(Share) {nQty.ToString("#,##0")}" : $"{nQty.ToString("#,##0")}";
            ValueAsString = Value.ToString("#,##0");
            FeeAsString = Fee.ToString("#,##0");
        }
    }

    public class CompanyData
    {
        public string? Name { get; set; }
        public string? Address { get; set; }
        public string? BankAccount { get; set; }
        public string? BankNumber { get; set; }
        public string? BankName { get; set; }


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
    }

    public class DailyReport
    {
        public string Identifier { get; set; } //Corresponds to either customer code or brokerage code
        public string ShareName { get; set; }
        public long GrossBuy { get; set; } //When saving value, Gross Buy and Sell actually stores Net
        public long GrossSell { get; set; }
        public string Rekening { get; set; }
        public bool QtyOrValue { get; set; }
        public string GrossBuyAsString { get; set; }
        public string GrossSellAsString { get; set; }
        public DailyReport(string _Identifier, long _GrossBuyQuantity, long _GrossSellQuantity, string _Rekening, bool _QtyOrValue, string _ShareName = "")
        {
            this.Identifier = _Identifier;
            this.GrossBuy = _GrossBuyQuantity;
            this.GrossSell = _GrossSellQuantity;
            this.Rekening = _Rekening;
            this.QtyOrValue = _QtyOrValue;
            this.GrossBuyAsString = $"{_GrossBuyQuantity:n0}";
            this.GrossSellAsString = $"{_GrossSellQuantity:n0}";
            this.ShareName = _ShareName;
        }
    }

    public class PersonelTracker
    {
        public string? CustomerCode { get; set; }
        public string? BrokerageCode { get; set; }
        public string? ShareName { get; set; }
        public long Stock { get { return stock; } set { stock = value; StockAsString = value.ToString("#,##0"); } }
        public string? StockAsString { get; set; }

        private long stock;
    }

    public class Settings
    {
        //Make sure that all the bool properties are first and are in order
        public bool AutoArchive { get; set; }
        public bool AutoReopenForms { get; set; }
        public bool AutoSavePDF { get; set; }
        public string PdfPath { get; set; }
        public string ExcelPath { get; set; }

        public Settings()
        {
            AutoArchive = true;
            AutoReopenForms = true;
            AutoSavePDF = false;
            PdfPath = "C:\\";
            ExcelPath = "C:\\";
        }
    }

    public class Paths
    {
        public static string CustomerData { get; set; } = "../data/customerData.json";
        public static string BrokerageData { get; set; } = "../data/brokerageData.json";
        public static string CompanyData { get; set; } = "../data/companyData.json";
        public static string Settings { get; set; } = "../data/settings.json";
        public static string TradeData { get; set; } = "../data/tradeData.json";
        public static string Archive { get; set; } = "../data/archive";
        public static string DailyReport { get; set; } = "../data/dailyReport";
        public static string MonthlyReport { get; set; } = "../data/monthlyReport";
        public static string DailyReportFront { get; set; } = "../data/dailyReport/front";
        public static string DailyReportBack { get; set; } = "../data/dailyReport/back";
        public static string MonthlyReportFront { get; set; } = "../data/monthlyReport/front";
        public static string MonthlyReportBack { get; set; } = "../data/monthlyReport/back";
        public static string PersonelTracker { get; set; } = "../data/personelTracker.json";
    }
}