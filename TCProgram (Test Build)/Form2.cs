using Newtonsoft.Json;
using System.Globalization;

namespace TCProgram
{
    public partial class Form2 : Form
    {
        public Form2()
        {
            InitializeComponent();
            RefreshGrid();
        }

        private void Form2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                CustomerButton_Click(sender, e);
            }
            if (e.KeyCode == Keys.F4)
            {
                BrokerageButton_Click(sender, e);
            }
            if (e.KeyCode == Keys.Escape)
            {
                this.Close();
            }
        }

        //Cannot directly go to CustomerButton_Click because of extra parameter i
        private void CustomerButtonRedirect(object sender, EventArgs e) { CustomerButton_Click(sender, e); }

        private void CustomerButton_Click(object? sender, EventArgs e, int i = -1)
        {
            if (sender == null) { return; }
            List<CustomerInfo> CustomerList = new();
            Form inputBox = new()
            {
                Text = (i == -1) ? "Customer Form" : "Edit",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 680,
                BackColor = Color.DarkRed,
                ForeColor = Color.White,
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

            System.Windows.Forms.TextBox CustomerCode = new();
            CustomerCode.GotFocus += Text_SelectAll;
            CustomerCode.SetBounds(250, 10, 230, 30);

            Label NameLabel = new();
            NameLabel.Text = "Customer Name:";
            NameLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox CustomerName = new();
            CustomerName.GotFocus += Text_SelectAll;
            CustomerName.SetBounds(250, 40, 230, 20);

            Label AddressLabel = new();
            AddressLabel.Text = "Adress:";
            AddressLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox Address = new();
            Address.GotFocus += Text_SelectAll;
            Address.SetBounds(250, 70, 230, 20);

            Label PhoneLabel = new();
            PhoneLabel.Text = "Phone:";
            PhoneLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox Phone = new();
            Phone.GotFocus += Text_SelectAll;
            Phone.SetBounds(250, 100, 230, 20);

            Label EmailAddressLabel = new();
            EmailAddressLabel.Text = "Email Adress:";
            EmailAddressLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox EmailAddress = new();
            EmailAddress.GotFocus += Text_SelectAll;
            EmailAddress.SetBounds(250, 130, 230, 20);

            Label RekeningBank1Label = new();
            RekeningBank1Label.Text = "Rekening Bank:";
            RekeningBank1Label.SetBounds(10, 160, 230, 20);

            System.Windows.Forms.TextBox RekeningBank1 = new();
            RekeningBank1.GotFocus += Text_SelectAll;
            RekeningBank1.SetBounds(250, 160, 230, 20);

            Label RekeningNo1Label = new();
            RekeningNo1Label.Text = "Rekening No:";
            RekeningNo1Label.SetBounds(10, 190, 230, 20);

            System.Windows.Forms.TextBox RekeningNo1 = new();
            RekeningNo1.GotFocus += Text_SelectAll;
            RekeningNo1.SetBounds(250, 190, 230, 20);

            Label RekeningName1Label = new();
            RekeningName1Label.Text = "Rekening Name:";
            RekeningName1Label.SetBounds(10, 220, 230, 20);

            System.Windows.Forms.TextBox RekeningName1 = new();
            RekeningName1.GotFocus += Text_SelectAll;
            RekeningName1.SetBounds(250, 220, 230, 20);

            Label BuyFeeLabel = new();
            BuyFeeLabel.Text = "Buy Fee (%):";
            BuyFeeLabel.SetBounds(10, 250, 230, 20);

            System.Windows.Forms.TextBox BuyFee = new();
            BuyFee.GotFocus += Text_SelectAll;
            BuyFee.SetBounds(250, 250, 230, 20);

            Label SellFeeLabel = new();
            SellFeeLabel.Text = "Sell Fee (%):";
            SellFeeLabel.SetBounds(10, 280, 230, 20);

            System.Windows.Forms.TextBox SellFee = new();
            SellFee.GotFocus += Text_SelectAll;
            SellFee.SetBounds(250, 280, 230, 20);

            Label RebateLabel = new();
            RebateLabel.Text = "Rebate (per bio):";
            RebateLabel.SetBounds(10, 310, 230, 20);

            System.Windows.Forms.TextBox Rebate = new();
            Rebate.TextChanged += UpdateLocaleString;
            Rebate.GotFocus += Text_SelectAll;
            Rebate.SetBounds(250, 310, 230, 20);

            Label RekeningBank2Label = new();
            RekeningBank2Label.Text = "Rekening Bank:";
            RekeningBank2Label.SetBounds(10, 340, 230, 20);

            System.Windows.Forms.TextBox RekeningBank2 = new();
            RekeningBank2.GotFocus += Text_SelectAll;
            RekeningBank2.SetBounds(250, 340, 230, 20);

            Label RekeningNo2Label = new();
            RekeningNo2Label.Text = "Rekening No:";
            RekeningNo2Label.SetBounds(10, 370, 230, 20);

            System.Windows.Forms.TextBox RekeningNo2 = new();
            RekeningNo2.GotFocus += Text_SelectAll;
            RekeningNo2.SetBounds(250, 370, 230, 20);

            Label RekeningName2Label = new();
            RekeningName2Label.Text = "Rekening Name:";
            RekeningName2Label.SetBounds(10, 400, 230, 20);

            System.Windows.Forms.TextBox RekeningName2 = new();
            RekeningName2.GotFocus += Text_SelectAll;
            RekeningName2.SetBounds(250, 400, 230, 20);

            Label CurrencyLabel = new();
            CurrencyLabel.Text = "Currency:";
            CurrencyLabel.SetBounds(10, 430, 230, 20);

            System.Windows.Forms.TextBox Currency = new();
            Currency.GotFocus += Text_SelectAll;
            Currency.SetBounds(250, 430, 230, 20);

            Label StartDateLabel = new();
            StartDateLabel.Text = "Start Project Date:";
            StartDateLabel.SetBounds(10, 460, 230, 20);

            System.Windows.Forms.TextBox StartDate = new();
            StartDate.GotFocus += Text_SelectAll;
            StartDate.SetBounds(250, 460, 230, 20);

            Label OfficeLabel = new();
            OfficeLabel.Text = "Office:";
            OfficeLabel.SetBounds(10, 490, 230, 20);

            System.Windows.Forms.TextBox Office = new();
            Office.GotFocus += Text_SelectAll;
            Office.SetBounds(250, 490, 230, 20);

            Label SalesPersonLabel = new();
            SalesPersonLabel.Text = "Sales Person:";
            SalesPersonLabel.SetBounds(10, 520, 230, 20);

            System.Windows.Forms.TextBox SalesPerson = new();
            SalesPerson.GotFocus += Text_SelectAll;
            SalesPerson.SetBounds(250, 520, 230, 20);

            Label MateraiLabel = new();
            MateraiLabel.Text = "Materai:";
            MateraiLabel.SetBounds(10, 550, 230, 20);

            CheckBox Materai = new();
            Materai.SetBounds(250, 550, 230, 20);

            System.Windows.Forms.Button Enter = new();
            Enter.Text = "Enter";
            Enter.DialogResult = DialogResult.OK;
            inputBox.AcceptButton = Enter;
            Enter.SetBounds(200, 585, 110, 40);

            inputBox.Controls.Add(CodeLabel);
            inputBox.Controls.Add(CustomerCode);
            inputBox.Controls.Add(NameLabel);
            inputBox.Controls.Add(CustomerName);
            inputBox.Controls.Add(AddressLabel);
            inputBox.Controls.Add(Address);
            inputBox.Controls.Add(PhoneLabel);
            inputBox.Controls.Add(Phone);
            inputBox.Controls.Add(EmailAddressLabel);
            inputBox.Controls.Add(EmailAddress);
            inputBox.Controls.Add(RekeningBank1Label);
            inputBox.Controls.Add(RekeningBank1);
            inputBox.Controls.Add(RekeningNo1Label);
            inputBox.Controls.Add(RekeningNo1);
            inputBox.Controls.Add(RekeningName1Label);
            inputBox.Controls.Add(RekeningName1);
            inputBox.Controls.Add(BuyFeeLabel);
            inputBox.Controls.Add(BuyFee);
            inputBox.Controls.Add(SellFeeLabel);
            inputBox.Controls.Add(SellFee);
            inputBox.Controls.Add(RebateLabel);
            inputBox.Controls.Add(Rebate);
            inputBox.Controls.Add(RekeningBank2Label);
            inputBox.Controls.Add(RekeningBank2);
            inputBox.Controls.Add(RekeningNo2Label);
            inputBox.Controls.Add(RekeningNo2);
            inputBox.Controls.Add(RekeningName2Label);
            inputBox.Controls.Add(RekeningName2);
            inputBox.Controls.Add(CurrencyLabel);
            inputBox.Controls.Add(Currency);
            inputBox.Controls.Add(StartDateLabel);
            inputBox.Controls.Add(StartDate);
            inputBox.Controls.Add(OfficeLabel);
            inputBox.Controls.Add(Office);
            inputBox.Controls.Add(SalesPersonLabel);
            inputBox.Controls.Add(SalesPerson);
            inputBox.Controls.Add(MateraiLabel);
            inputBox.Controls.Add(Materai);
            inputBox.Controls.Add(Enter);

            //Checks if function is called from the smaller customer buttons
            if (i != -1)
            {
                CustomerList = ReadCustomerData();
                CustomerInfo Customer = CustomerList[i];
                CustomerCode.Text = Customer.CustomerCode;
                CustomerName.Text = Customer.CustomerName;
                Address.Text = Customer.Address;
                Phone.Text = Customer.Phone;
                EmailAddress.Text = Customer.EmailAddress;
                RekeningBank1.Text = Customer.RekeningBank;
                RekeningNo1.Text = Customer.RekeningNumber;
                RekeningName1.Text = Customer.RekeningName;
                BuyFee.Text = Convert.ToString(Customer.BuyFee, CultureInfo.GetCultureInfo("en-US"));
                SellFee.Text = Convert.ToString(Customer.SellFee, CultureInfo.GetCultureInfo("en-US"));
                Rebate.Text = Convert.ToString(Customer.Rebate, CultureInfo.GetCultureInfo("en-US"));
                RekeningBank2.Text = Customer.RekeningBankRebate;
                RekeningNo2.Text = Customer.RekeningNumberRebate;
                RekeningName2.Text = Customer.RekeningNameRebate;
                Currency.Text = Customer.Currency;
                StartDate.Text = Customer.StartProjectDate;
                Office.Text = Customer.Office;
                SalesPerson.Text = Customer.SalesPerson;
                Materai.Checked = Customer.Materai;
                Enter.DialogResult = DialogResult.Continue;
                Enter.SetBounds(100, 585, 105, 40);

                System.Windows.Forms.Button Delete = new();
                Delete.Text = "Delete";
                Delete.DialogResult = DialogResult.No;
                Delete.SetBounds(305, 585, 105, 40);
                inputBox.Controls.Add(Delete);
            }

            inputBox.KeyDown += Form1.CloseWhenEscaped;

            //Runs if it is creating a new item
            if (inputBox.ShowDialog() == DialogResult.OK)
            {
                //Converts strings to decimals
                decimal nBuyFee = 0;
                decimal nSellFee = 0;
                int nRebate = 0;
                try
                {
                    nBuyFee = (BuyFee.Text == "") ? 0 : Convert.ToDecimal(BuyFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nSellFee = (SellFee.Text == "") ? 0 : Convert.ToDecimal(SellFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nRebate = (Rebate.Text == "") ? 0 : Convert.ToInt32(Rebate.Text!.Replace(",", ""));
                }
                catch (Exception)
                {
                    MessageBox.Show("Could not convert string");
                }

                CustomerList = ReadCustomerData();
                CustomerList.Add(new CustomerInfo(CustomerCode.Text!, CustomerName.Text!, Address.Text!, Phone.Text!, EmailAddress.Text!, RekeningBank1.Text!, RekeningNo1.Text!, RekeningName1.Text!, nBuyFee, nSellFee, nRebate, RekeningBank2.Text!, RekeningNo2.Text!, RekeningName2.Text!, Currency.Text!, StartDate.Text!, Office.Text!, SalesPerson.Text!, Materai.Checked));
                WriteCustomerData(CustomerList);

                RefreshGrid();
            }

            //Runs if editing an item
            if (inputBox.DialogResult == DialogResult.Continue)
            {
                //Converts strings to decimals
                decimal nBuyFee = 0;
                decimal nSellFee = 0;
                int nRebate = 0;
                try
                {

                    nBuyFee = (BuyFee.Text == "") ? 0 : Convert.ToDecimal(BuyFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nSellFee = (SellFee.Text == "") ? 0 : Convert.ToDecimal(SellFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nRebate = (Rebate.Text == "") ? 0 : Convert.ToInt32(Rebate.Text!.Replace(",", ""));
                }
                catch (Exception)
                {
                    MessageBox.Show("Could not convert string");
                }

                CustomerList[i] = new CustomerInfo(CustomerCode.Text, CustomerName.Text, Address.Text, Phone.Text, EmailAddress.Text, RekeningBank1.Text, RekeningNo1.Text, RekeningName1.Text, nBuyFee, nSellFee, nRebate, RekeningBank2.Text, RekeningNo2.Text, RekeningName2.Text, Currency.Text, StartDate.Text, Office.Text, SalesPerson.Text, Materai.Checked);
                WriteCustomerData(CustomerList);

                RefreshGrid();
            }

            //Runs if deleting an item
            if (inputBox.DialogResult == DialogResult.No)
            {
                CustomerList.RemoveAt(i);
                WriteCustomerData(CustomerList);
                RefreshGrid();
            }
        }

        //Cannot directly go to BrokerageButton_Click because of extra parameter i
        private void BrokerageButtonRedirect(object sender, EventArgs e) { BrokerageButton_Click(sender, e); }

        private void BrokerageButton_Click(object? sender, EventArgs e, int i = -1)
        {
            if (sender == null) { return; }
            List<BrokerageInfo> BrokerageList = new();
            Form inputBox = new()
            {
                Text = (i == -1) ? "Brokerage Form" : "Edit",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                Width = 510,
                Height = 590,
                BackColor = Color.ForestGreen,
                ForeColor = Color.White,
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

            System.Windows.Forms.TextBox BrokerageCode = new();
            BrokerageCode.GotFocus += Text_SelectAll;
            BrokerageCode.SetBounds(250, 10, 230, 30);

            Label NameLabel = new();
            NameLabel.Text = "Brokerage Name:";
            NameLabel.SetBounds(10, 40, 230, 20);

            System.Windows.Forms.TextBox BrokerageName = new();
            BrokerageName.GotFocus += Text_SelectAll;
            BrokerageName.SetBounds(250, 40, 230, 20);

            Label SalesPersonLabel = new();
            SalesPersonLabel.Text = "Sales Person:";
            SalesPersonLabel.SetBounds(10, 70, 230, 20);

            System.Windows.Forms.TextBox SalesPerson = new();
            SalesPerson.GotFocus += Text_SelectAll;
            SalesPerson.SetBounds(250, 70, 230, 20);

            Label PhoneLabel = new();
            PhoneLabel.Text = "Phone:";
            PhoneLabel.SetBounds(10, 100, 230, 20);

            System.Windows.Forms.TextBox Phone = new();
            Phone.GotFocus += Text_SelectAll;
            Phone.SetBounds(250, 100, 230, 20);

            Label OfficeLabel = new();
            OfficeLabel.Text = "Office:";
            OfficeLabel.SetBounds(10, 130, 230, 20);

            System.Windows.Forms.TextBox Office = new();
            Office.GotFocus += Text_SelectAll;
            Office.SetBounds(250, 130, 230, 20);

            Label EmailAddressLabel = new();
            EmailAddressLabel.Text = "Email Address:";
            EmailAddressLabel.SetBounds(10, 160, 230, 20);

            System.Windows.Forms.TextBox EmailAddress = new();
            EmailAddress.GotFocus += Text_SelectAll;
            EmailAddress.SetBounds(250, 160, 230, 20);

            Label PWLabel = new();
            PWLabel.Text = "PW:";
            PWLabel.SetBounds(10, 190, 230, 20);

            System.Windows.Forms.TextBox PW = new();
            PW.GotFocus += Text_SelectAll;
            PW.SetBounds(250, 190, 230, 20);

            Label AccountNameLabel = new();
            AccountNameLabel.Text = "Account Name:";
            AccountNameLabel.SetBounds(10, 220, 230, 20);

            System.Windows.Forms.TextBox AccountName = new();
            AccountName.GotFocus += Text_SelectAll;
            AccountName.SetBounds(250, 220, 230, 20);

            Label SIDNumberLabel = new();
            SIDNumberLabel.Text = "SIDNumber:";
            SIDNumberLabel.SetBounds(10, 250, 230, 20);

            System.Windows.Forms.TextBox SIDNumber = new();
            SIDNumber.GotFocus += Text_SelectAll;
            SIDNumber.SetBounds(250, 250, 230, 20);

            Label RekeningBankLabel = new();
            RekeningBankLabel.Text = "Rekening Bank:";
            RekeningBankLabel.SetBounds(10, 280, 230, 20);

            System.Windows.Forms.TextBox RekeningBank = new();
            RekeningBank.GotFocus += Text_SelectAll;
            RekeningBank.SetBounds(250, 280, 230, 20);

            Label RekeningNoLabel = new();
            RekeningNoLabel.Text = "Rekening No:";
            RekeningNoLabel.SetBounds(10, 310, 230, 20);

            System.Windows.Forms.TextBox RekeningNo = new();
            RekeningNo.GotFocus += Text_SelectAll;
            RekeningNo.SetBounds(250, 310, 230, 20);

            Label RekeningNameLabel = new();
            RekeningNameLabel.Text = "Rekening Name:";
            RekeningNameLabel.SetBounds(10, 340, 230, 20);

            System.Windows.Forms.TextBox RekeningName = new();
            RekeningName.GotFocus += Text_SelectAll;
            RekeningName.SetBounds(250, 340, 230, 20);

            Label BuyFeeLabel = new();
            BuyFeeLabel.Text = "Buy Fee (%):";
            BuyFeeLabel.SetBounds(10, 370, 230, 20);

            System.Windows.Forms.TextBox BuyFee = new();
            BuyFee.GotFocus += Text_SelectAll;
            BuyFee.SetBounds(250, 370, 230, 20);

            Label SellFeeLabel = new();
            SellFeeLabel.Text = "Sell Fee (%):";
            SellFeeLabel.SetBounds(10, 400, 230, 20);

            System.Windows.Forms.TextBox SellFee = new();
            SellFee.GotFocus += Text_SelectAll;
            SellFee.SetBounds(250, 400, 230, 20);

            Label RebateLabel = new();
            RebateLabel.Text = "Rebate (per bio):";
            RebateLabel.SetBounds(10, 430, 230, 20);

            System.Windows.Forms.TextBox Rebate = new();
            Rebate.TextChanged += UpdateLocaleString;
            Rebate.GotFocus += Text_SelectAll;
            Rebate.SetBounds(250, 430, 230, 20);

            Label RewardLabel = new();
            RewardLabel.Text = "Reward (per bio):";
            RewardLabel.SetBounds(10, 460, 230, 20);

            System.Windows.Forms.TextBox Reward = new();
            Reward.TextChanged += UpdateLocaleString;
            Reward.GotFocus += Text_SelectAll;
            Reward.SetBounds(250, 460, 230, 20);

            System.Windows.Forms.Button Enter = new();
            Enter.Text = "Enter";
            Enter.DialogResult = DialogResult.OK;
            inputBox.AcceptButton = Enter;
            Enter.SetBounds(200, 495, 110, 40);
            
            inputBox.KeyDown += Form1.CloseWhenEscaped;

            inputBox.Controls.Add(CodeLabel);
            inputBox.Controls.Add(BrokerageCode);
            inputBox.Controls.Add(NameLabel);
            inputBox.Controls.Add(BrokerageName);
            inputBox.Controls.Add(SalesPersonLabel);
            inputBox.Controls.Add(SalesPerson);
            inputBox.Controls.Add(PhoneLabel);
            inputBox.Controls.Add(Phone);
            inputBox.Controls.Add(OfficeLabel);
            inputBox.Controls.Add(Office);
            inputBox.Controls.Add(EmailAddressLabel);
            inputBox.Controls.Add(EmailAddress);
            inputBox.Controls.Add(PWLabel);
            inputBox.Controls.Add(PW);
            inputBox.Controls.Add(AccountNameLabel);
            inputBox.Controls.Add(AccountName);
            inputBox.Controls.Add(SIDNumberLabel);
            inputBox.Controls.Add(SIDNumber);
            inputBox.Controls.Add(RekeningBankLabel);
            inputBox.Controls.Add(RekeningBank);
            inputBox.Controls.Add(RekeningNoLabel);
            inputBox.Controls.Add(RekeningNo);
            inputBox.Controls.Add(RekeningNameLabel);
            inputBox.Controls.Add(RekeningName);
            inputBox.Controls.Add(BuyFeeLabel);
            inputBox.Controls.Add(BuyFee);
            inputBox.Controls.Add(SellFeeLabel);
            inputBox.Controls.Add(SellFee);
            inputBox.Controls.Add(RebateLabel);
            inputBox.Controls.Add(Rebate);
            inputBox.Controls.Add(RewardLabel);
            inputBox.Controls.Add(Reward);
            inputBox.Controls.Add(Enter);

            //Checks if function is called from the smaller customer buttons
            if (i != -1)
            {
                BrokerageList = ReadBrokerageData();
                BrokerageInfo Brokerage = BrokerageList[i];
                BrokerageCode.Text = Brokerage.BrokerageCode;
                BrokerageName.Text = Brokerage.BrokerageName;
                SalesPerson.Text = Brokerage.SalesPerson;
                Phone.Text = Brokerage.Phone;
                Office.Text = Brokerage.Office;
                EmailAddress.Text = Brokerage.EmailAddress;
                PW.Text = Brokerage.PW;
                AccountName.Text = Brokerage.AccountName;
                SIDNumber.Text = Brokerage.SIDNumber;
                RekeningBank.Text = Brokerage.RekeningBank;
                RekeningNo.Text = Brokerage.RekeningNumber;
                RekeningName.Text = Brokerage.RekeningName;
                BuyFee.Text = Convert.ToString(Brokerage.BuyFee, CultureInfo.GetCultureInfo("en-US"));
                SellFee.Text = Convert.ToString(Brokerage.SellFee, CultureInfo.GetCultureInfo("en-US"));
                Rebate.Text = Convert.ToString(Brokerage.Rebate, CultureInfo.GetCultureInfo("en-US"));
                Reward.Text = Convert.ToString(Brokerage.Reward, CultureInfo.GetCultureInfo("en-US"));
                Enter.DialogResult = DialogResult.Continue;
                Enter.SetBounds(100, 495, 105, 40);

                System.Windows.Forms.Button Delete = new();
                Delete.Text = "Delete";
                Delete.DialogResult = DialogResult.No;
                Delete.SetBounds(305, 495, 105, 40);
                inputBox.Controls.Add(Delete);
            }

            //Runs if creating a new item
            if (inputBox.ShowDialog() == DialogResult.OK)
            {
                //Converts strings to ints and decimals
                decimal nBuyFee = 0;
                decimal nSellFee = 0;
                int nRebate = 0;
                int nReward = 0;
                try
                {
                    nBuyFee = (BuyFee.Text == "") ? 0 : Convert.ToDecimal(BuyFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nSellFee = (SellFee.Text == "") ? 0 : Convert.ToDecimal(SellFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nRebate = (Rebate.Text == "") ? 0 : Convert.ToInt32(Rebate.Text!.Replace(",", "")); ;
                    nReward = (Reward.Text == "") ? 0 : Convert.ToInt32(Reward.Text!.Replace(",", "")); ;
                }
                catch (Exception)
                {
                    MessageBox.Show("Could not convert string");
                }

                BrokerageList = ReadBrokerageData();
                BrokerageList.Add(new BrokerageInfo(BrokerageCode.Text!, BrokerageName.Text!, SalesPerson.Text!, Phone.Text!, Office.Text!, EmailAddress.Text!, PW.Text!, AccountName.Text!, SIDNumber.Text!, RekeningBank.Text!, RekeningNo.Text!, RekeningName.Text!, nBuyFee, nSellFee, nRebate, nReward));
                WriteBrokerageData(BrokerageList);

                RefreshGrid();
            }

            //Runs if editing an item
            if (inputBox.DialogResult == DialogResult.Continue)
            {
                //Converts strings to decimals
                decimal nBuyFee = 0;
                decimal nSellFee = 0;
                int nRebate = 0;
                int nReward = 0;
                try
                {

                    nBuyFee = (BuyFee.Text == "") ? 0 : Convert.ToDecimal(BuyFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nSellFee = (SellFee.Text == "") ? 0 : Convert.ToDecimal(SellFee.Text, System.Globalization.CultureInfo.InvariantCulture);
                    nRebate = (Rebate.Text == "") ? 0 : Convert.ToInt32(Rebate.Text!.Replace(",", "")); ;
                    nReward = (Reward.Text == "") ? 0 : Convert.ToInt32(Reward.Text!.Replace(",", ""));
                }
                catch (Exception)
                {
                    MessageBox.Show("Could not convert string");
                }

                BrokerageList[i] = new BrokerageInfo(BrokerageCode.Text!, BrokerageName.Text!, SalesPerson.Text!, Phone.Text!, Office.Text!, EmailAddress.Text!, PW.Text!, AccountName.Text!, SIDNumber.Text!, RekeningBank.Text!, RekeningNo.Text!, RekeningName.Text!, nBuyFee, nSellFee, nRebate, nReward);
                WriteBrokerageData(BrokerageList);

                RefreshGrid();
            }

            if (inputBox.DialogResult == DialogResult.No)
            {
                BrokerageList.RemoveAt(i);
                WriteBrokerageData(BrokerageList);
                RefreshGrid();
            }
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
                int number;
                if (textBox == null || textBox.Text == "") { return; }
                number = Convert.ToInt32(textBox.Text.Replace(",", ""));
                int countInit = textBox.Text.Split(new[] { ',' }, StringSplitOptions.None).Length - 1;

                string formattedNumber = number.ToString("#,##0", CultureInfo.GetCultureInfo("en-US"));
                textBox.Text = formattedNumber;
                int countFinal = formattedNumber.Split(new[] { ',' }, StringSplitOptions.None).Length - 1;
                //Shifts the selection to the right if comma is added, and left if comma is removed
                textBox.SelectionStart = (cursorPosition > 0) ? cursorPosition + countFinal - countInit : cursorPosition;
            }
            catch (Exception) { MessageBox.Show($"Only accepts numbers as inputs"); textBox.SelectionLength = 0; textBox.SelectionStart = cursorPosition; SendKeys.Send("{BS}"); }
        }

        private void RefreshGrid()
        {
            List<CustomerInfo> CustomerList = ReadCustomerData();
            List<BrokerageInfo> BrokerageList = ReadBrokerageData();
            //Deletes all existing buttons except for the Customer and Brokerage buttons
            while (tableLayoutPanel1.Controls.Count > 2)
            {
                tableLayoutPanel1.Controls[2].Dispose();
            }

            //Creates buttons for the customers
            for (int i = 0; i < CustomerList.Count; i++)
            {
                CustomerInfo CustomerInfo = CustomerList[i];
                System.Windows.Forms.Button button = new();
                button.Text = CustomerList[i].CustomerCode;
                button.BackColor = Color.DarkRed;
                button.ForeColor = Color.White;
                button.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point);
                button.Dock = DockStyle.Fill;
                //TODO: WHAT????
                function(i); void function(int i) { button.Click += (s, e) => CustomerButton_Click(s, e, i); }
                int column = i % 3;
                int row = Convert.ToInt16(Math.Floor((double)i / 3) + 1);
                if (row > tableLayoutPanel1.RowCount)
                {
                    tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
                }
                tableLayoutPanel1.Controls.Add(button, column, row);
            }
            //Creates buttons for the brokerage
            for (int i = 0; i < BrokerageList.Count; i++)
            {
                BrokerageInfo BrokerageInfo = BrokerageList[i];
                System.Windows.Forms.Button button = new();
                button.Text = BrokerageList[i].BrokerageCode;
                button.BackColor = Color.ForestGreen;
                button.ForeColor = Color.White;
                button.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point);
                button.Dock = DockStyle.Fill;
                //TODO: WHAT????
                function(i); void function(int i) { button.Click += (s, e) => BrokerageButton_Click(s, e, i); }
                int column = (i % 3) + 3;
                int row = Convert.ToInt16(Math.Floor((double)i / 3) + 1);
                if (row > tableLayoutPanel1.RowCount - 1)
                {
                    tableLayoutPanel1.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));
                }
                tableLayoutPanel1.Controls.Add(button, column, row);
            }
        }

        private static List<CustomerInfo> ReadCustomerData()
        {
            List<CustomerInfo> CustomerList = new();
            try { CustomerList = JsonConvert.DeserializeObject<List<CustomerInfo>>(File.ReadAllText(Paths.CustomerData))!; }
            catch (Exception) { Directory.CreateDirectory("../data/"); File.WriteAllText(Paths.CustomerData, JsonConvert.SerializeObject(CustomerList)); }
            return CustomerList;
        }

        private static List<BrokerageInfo> ReadBrokerageData()
        {
            List<BrokerageInfo> BrokerageList = new();
            try { BrokerageList = JsonConvert.DeserializeObject<List<BrokerageInfo>>(File.ReadAllText(Paths.BrokerageData))!; }
            catch (Exception) { Directory.CreateDirectory("../data/"); File.WriteAllText(Paths.BrokerageData, JsonConvert.SerializeObject(BrokerageList)); }
            return BrokerageList;
        }

        private static void WriteCustomerData(List<CustomerInfo> CustomerList)
        {
            Directory.CreateDirectory("../data/");
            File.WriteAllText(Paths.CustomerData, JsonConvert.SerializeObject(CustomerList));
        }

        private static void WriteBrokerageData(List<BrokerageInfo> BrokerageList)
        {
            Directory.CreateDirectory("../data/");
            File.WriteAllText(Paths.BrokerageData, JsonConvert.SerializeObject(BrokerageList));
        }

        private void ResizeTableLayoutPanel(object sender, EventArgs e)
        {
            Panel panel = (Panel)sender;
            tableLayoutPanel1.Height = (panel.Height * tableLayoutPanel1.RowCount) / 10;
            tableLayoutPanel1.Width = panel.Width;
        }
    }

    public class PersonelInfo
    {
        public string? Phone { get; set; }
        public string? EmailAddress { get; set; }
        public string? RekeningBank { get; set; }
        public string? RekeningNumber { get; set; }
        public string? RekeningName { get; set; }
        public decimal BuyFee { get; set; }
        public decimal SellFee { get; set; }

    }

    public class CustomerInfo : PersonelInfo
    {
        public string CustomerCode { get; set; }
        public string CustomerName { get; set; }
        public string Address { get; set; }
        public int Rebate { get; set; }
        public string RekeningBankRebate { get; set; }
        public string RekeningNumberRebate { get; set; }
        public string RekeningNameRebate { get; set; }
        public string Currency { get; set; }
        public string StartProjectDate { get; set; }
        public string Office { get; set; }
        public string SalesPerson { get; set; }
        public bool Materai { get; set; }

        public CustomerInfo(string nCustomerCode, string nCustomerName, string nAddress, string nPhone, string nEmailAddress, string nRekB1, string nRekNo1, string nRekNa1, decimal nBuyFee, decimal nSellFee, int nRebate, string nRekB2, string nRekNo2, string nRekNa2, string nCurrency, string nStartDate, string nOffice, string nSalesPerson, bool nMaterai)
        {
            CustomerCode = nCustomerCode;
            CustomerName = nCustomerName;
            Address = nAddress;
            Phone = nPhone;
            EmailAddress = nEmailAddress;
            RekeningBank = nRekB1;
            RekeningNumber = nRekNo1;
            RekeningName = nRekNa1;
            BuyFee = nBuyFee;
            SellFee = nSellFee;
            Rebate = nRebate;
            RekeningBankRebate = nRekB2;
            RekeningNumberRebate = nRekNo2;
            RekeningNameRebate = nRekNa2;
            Currency = nCurrency;
            StartProjectDate = nStartDate;
            Office = nOffice;
            SalesPerson = nSalesPerson;
            Materai = nMaterai;
        }
    }

    public class BrokerageInfo : PersonelInfo
    {
        public string? BrokerageCode { get; set; }
        public string? BrokerageName { get; set; }
        public string? SalesPerson { get; set; }
        public string? Office { get; set; }
        public string? PW { get; set; }
        public string? AccountName { get; set; }
        public string? SIDNumber { get; set; }
        public int? Rebate { get; set; }
        public int Reward { get; set; } = 0;

        public BrokerageInfo(string nBrokerageCode, string nBrokerageName, string nSalesPerson, string nPhone, string nOffice, string nEmailAddress, string nPW, string nAccountName, string nSIDNumber, string nRekB, string nRekNo, string nRekNa, decimal nBuyFee, decimal nSellFee, int nRebate, int nReward)
        {
            BrokerageCode = nBrokerageCode;
            BrokerageName = nBrokerageName;
            SalesPerson = nSalesPerson;
            Phone = nPhone;
            Office = nOffice;
            EmailAddress = nEmailAddress;
            PW = nPW;
            AccountName = nAccountName;
            SIDNumber = nSIDNumber;
            RekeningBank = nRekB;
            RekeningNumber = nRekNo;
            RekeningName = nRekNa;
            BuyFee = nBuyFee;
            SellFee = nSellFee;
            Rebate = nRebate;
            Reward = nReward;
        }
    }
}
