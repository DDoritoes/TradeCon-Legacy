using Newtonsoft.Json;
using System.Reflection;

namespace TCProgram
{
    public partial class Form3 : Form
    {
        public Form3()
        {
            InitializeComponent();
            RefreshSettings();
            this.KeyDown += Form1.CloseWhenEscaped;
        }

        private void SettingsCheckList_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            //Make sure that all the bool properties are first and are in order
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            List<PropertyInfo> properties = typeof(Settings).GetProperties().ToList();
            bool checkedStatus = e.NewValue == CheckState.Checked;
            properties[e.Index].SetValue(settings, checkedStatus);

            WriteAsJson(Paths.Settings, settings);
        }

        private void RefreshSettings()
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            List<PropertyInfo> properties = typeof(Settings).GetProperties().ToList();
            for (int i = 0; i < SettingsCheckList.Items.Count; i++)
            {
                if (properties[i].GetValue(settings)!.ToString() == "True") { SettingsCheckList.SetItemChecked(i, true); }
            }
            RefreshButton(settings);
        }

        static private void WriteAsJson(string path, object data)
        {
            Directory.CreateDirectory("../data/");
            File.WriteAllText(path, JsonConvert.SerializeObject(data));
        }

        private void PDFFolderButton_Click(object sender, EventArgs e)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            DirectoryInfo OGDir = new(settings.PdfPath);
            try
            {
                FileInfo[] fileInfos = OGDir.GetFiles();

                settings.PdfPath = SelectFolder(settings.PdfPath);
                for (int i = 0; i < fileInfos.Length; i++)
                {
                    if (fileInfos[i].Extension != ".pdf") { continue; }
                    string targetFilePath = Path.Combine(settings.PdfPath, fileInfos[i].Name);
                    fileInfos[i].CopyTo(targetFilePath, true);
                    fileInfos[i].Delete();
                }
                RefreshButton(settings);
                WriteAsJson(Paths.Settings, settings);
            }
            catch
            {
                settings.PdfPath = SelectFolder("C:\\");
                RefreshButton(settings);
                WriteAsJson(Paths.Settings, settings);
            }
        }

        private void ExcelFolderButton_Click(object sender, EventArgs e)
        {
            Settings settings = ConvertJsonToObject<Settings>(Paths.Settings);
            try { settings.ExcelPath = SelectFolder(settings.ExcelPath); }
            catch { settings.ExcelPath = SelectFolder("C:\\"); }
            RefreshButton(settings);
            WriteAsJson(Paths.Settings, settings);
        }

        private void RefreshButton(Settings settings)
        {
            try { PDFFolderButton.Text = settings.PdfPath.Substring(settings.PdfPath.LastIndexOf("\\") + 1); }
            catch (Exception) { PDFFolderButton.Text = "Select Folder"; }
            try { ExcelFolderButton.Text = settings.ExcelPath.Substring(settings.ExcelPath.LastIndexOf("\\") + 1); }
            catch (Exception) { ExcelFolderButton.Text = "Select Folder"; }
            if (PDFFolderButton.Text == "") { PDFFolderButton.Text = "Select Folder"; }
            if (ExcelFolderButton.Text == "") { ExcelFolderButton.Text = "Select Folder"; }
        }

        static private string SelectFolder(string _InitialDirectory)
        {
            FolderBrowserDialog dlg = new()
            {
                InitialDirectory = Path.GetFullPath(_InitialDirectory)
            };

            //User didn't select a file so return a default value  
            if (dlg.ShowDialog() != DialogResult.OK)
                return _InitialDirectory;

            //Return the file the user selected  
            return dlg.SelectedPath;
        }

        static private dynamic ConvertJsonToObject<T>(string path) where T : new()
        {
            T _object = new();
            try { _object = JsonConvert.DeserializeObject<T>(File.ReadAllText(path)) ?? _object; }
            catch (Exception) { Directory.CreateDirectory("../data/"); File.WriteAllText(path, JsonConvert.SerializeObject(_object)); }
            return _object;
        }
    }
}
