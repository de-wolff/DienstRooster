using ServiceSchedule.Excel;
using ServiceSchedule.Helpers;
using ServiceSchedule.ImExport;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows.Input;
using System.Windows.Threading;

namespace ServiceSchedule.Model
{
    internal class ServiceMain : INotifyPropertyChanged
    {

        #region Private Fields

        private static readonly string CommentsColumn = Settings.Default.CommentsColumn;
        private static readonly string DateColumn = Settings.Default.DateColumn;
        private static readonly JsonSerializerOptions jsonOptions = new()
        {
            WriteIndented = true,
            ReferenceHandler = ReferenceHandler.Preserve
        };

        private readonly Dispatcher? dispatcher;
        private DataRowView? _selectedService;
        private bool createMode = false;
        private string? mExcelFile;
        private ServiceData? serviceData;

        #endregion Private Fields

        #region Public Constructors

        [SetsRequiredMembers]
        public ServiceMain(Dispatcher dispatcher)
        {
            this.dispatcher = dispatcher;
            ExcelFile = Settings.Default.BaseFile;
            Quarter = Settings.Default.Quarter;
            Year = Settings.Default.Year;
        }

        public ServiceMain()
        {
            using FileStream sw1 = File.OpenRead("dummy.json");
            serviceData = JsonSerializer.Deserialize<ServiceData>(sw1, jsonOptions);
            sw1.Close();
            Task.Run(() => FillUI());
        }

        #endregion Public Constructors

        #region Public Events

        public event PropertyChangedEventHandler? PropertyChanged;

        #endregion Public Events

        #region Public Properties

        public ICommand CmdCreateDocument
        { get { return new AsyncRelayCommand(OnCreateDocument); } }

        public ICommand CmdFromExcel
        { get { return new AsyncRelayCommand(OnFromExcel); } }

        public ICommand CmdMerge
        { get { return new AsyncRelayCommand(OnMerge); } }

        public ICommand CmdMergeExcel
        { get { return new AsyncRelayCommand(OnMergeExcel); } }

        public ICommand CmdSave
        { get { return new AsyncRelayCommand(OnSave); } }

        public ICommand CmdSend
        { get { return new AsyncRelayCommand(OnSend); } }
        public ICommand CmdStart
        { get { return new RelayCommand(OnStart); } }
        public bool CreateMode
        {
            get => createMode;
            set
            {
                createMode = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(CreateMode)));
            }
        }

        public string ExcelFile
        {
            get => mExcelFile ?? "";
            set
            {
                mExcelFile = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(ExcelFile)));
            }
        }

        public uint Quarter { get => Date.Quarter; set => Date.Quarter = value; }

        [JsonIgnore]
        public DataRowView? SelectedService
        {
            get => _selectedService;
            set
            {
                _selectedService = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(SelectedService)));
            }
        }

        public ServiceData? ServiceData { get => serviceData; set => serviceData = value; }

        [JsonIgnore]
        public DataTable Services { get; set; } = new DataTable();

        [JsonIgnore]
        public string TextButtonCreateExcel { get; init; } = Settings.Default.ButtonCreateExcel;

        [JsonIgnore]
        public string TextButtonFillSchedule { get; init; } = Settings.Default.ButtonFillSchedule;

        [JsonIgnore]
        public string TextButtonNew { get; init; } = Settings.Default.ButtonNew;

        [JsonIgnore]
        public string TextButtonSendEmail { get; init; } = Settings.Default.ButtonSendEmail;
        public string TextFile { get; init; } = Settings.Default.TextFile;
        public string TextQuarter { get; init; } = Settings.Default.TextQuarter;
        public string TextYear { get; init; } = Settings.Default.TextYear;
        public string Title
        { get { return Path.GetFileNameWithoutExtension(JsonSpecificFileName); } }

        public uint Year
        { get => Date.Year; set => Date.Year = value; }
        #endregion Public Properties

        #region Private Properties

        private SimpleDate Date { get; set; } = new SimpleDate();

        private string JsonGenericFileName
        {
            get
            {
                string baseFile = Path.GetFileName(ExcelFile);
                baseFile = baseFile[..^Path.GetExtension(baseFile).Length];
                return $"{baseFile}.json";
            }
        }

        private string JsonSpecificFileName
        {
            get
            {
                string baseFile = Path.GetFileName(ExcelFile);
                baseFile = baseFile[..^Path.GetExtension(baseFile).Length];
                return $"{baseFile}_{Year}Q{Quarter}.json";
            }
        }

        #endregion Private Properties

        #region Public Methods

        public void Init()
        {
            try
            {
                LoadFromJson();
                Task.Run(() => FillUI());
            }
            catch (Exception)
            {
                CreateMode = true;
            }
        }

        public async Task OnCreateDocument()
        {
            string salutation = Settings.Default.Salutation;
            string mailbody = Settings.Default.EmailBody;
            string baseName = Path.GetFileName(ExcelFile);
            baseName = baseName[..^Path.GetExtension(baseName).Length];
            baseName += $"_{Year}Q{Quarter}";
            string? pdfName = PdfCreator.CreatePdf(serviceData, baseName);
            if (pdfName == null)
                return;
            await SaveToJsonAsync();
            if (serviceData == null)
                return;
            try
            {
                using Outlook.Wrapper outlookWrapper = new();
                Outlook.Account? account = outlookWrapper.OpenAccount(Settings.Default.Mailbox) ?? throw new Exception();
                foreach (Person person in serviceData.Persons)
                {
                    if (string.IsNullOrEmpty(person.Email))
                        continue;
                    StringBuilder sb = new();
                    sb.AppendLine($"{salutation} {person.Name},");
                    sb.AppendLine();
                    sb.AppendLine($"{mailbody}");

                    Outlook.MailItem mailItem = new(account, baseName, sb.ToString(), person.Email ?? "");
                    mailItem.AddAttachment(pdfName);
                    if (person.HasPersonalData(serviceData))
                    {
                        string? personalPdfName = person.CreatePersonalPdf(serviceData, baseName);
                        if (personalPdfName != null)
                        {
                            mailItem.AddAttachment(personalPdfName);
                            try
                            {
                                File.Delete(personalPdfName);
                            }
                            catch (Exception ex)
                            {
                                Debug.WriteLine($"Error deleting file {personalPdfName}: {ex.Message}");
                            }
                        }
                    }
                    mailItem.Send(account);
                }
                try
                {
                    File.Delete(pdfName);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Error deleting file {pdfName}: {ex.Message}");
                }
            }
            finally
            { }
        }

        #endregion Public Methods

        #region Internal Methods

        internal static DataRow ServiceToRow(DataTable table, Service service)
        {
            DataRow dataRow = table.NewRow();
            dataRow[DateColumn] = service;
            dataRow[CommentsColumn] = service;
            foreach (Role functie in service.Roles)
            {
                if (!functie.RoleDescription.Hide)
                    dataRow[functie.RoleDescription.Role] = functie;
            }
            return dataRow;
        }

        internal async Task AddServiceColumn(DataTable table, string? columnName, Type type)
        {
            if ((dispatcher != null) && (dispatcher != Dispatcher.CurrentDispatcher) && false)
            {
                await dispatcher.BeginInvoke(() => table.Columns.Add(columnName, type));
            }
            else
            {
                table.Columns.Add(columnName, type);
            }
        }

        internal async Task<DataTable> CreateTable()
        {
            if ((dispatcher != null) && (dispatcher != Dispatcher.CurrentDispatcher) && false)
            {
                return await dispatcher.InvokeAsync(() =>
                {
                    return new DataTable();
                });
            }
            else
            {
                return new DataTable();
            }
        }

        internal void DeleteDienst()
        {
            if (SelectedService?.Row is DataRow dataRow)
            {
                if (dataRow[DateColumn] is Service dienst)
                {
                    ServiceData?.Services.Remove(dienst);
                    Services!.Rows.Remove(dataRow);
                }
            }
        }

        internal async Task FillUI()
        {
            DataTable table = new();

            if (serviceData != null)
            {
                if (!table.Columns.Contains(DateColumn))
                {
                    table.Columns.Add(DateColumn, typeof(Service));
                }
                if (!table.Columns.Contains(CommentsColumn))
                {
                    await AddServiceColumn(table, CommentsColumn, typeof(Service));
                }
                var roles = serviceData.Roles as IEnumerable<RoleDescription>;
                foreach (RoleDescription fb in roles.Reverse())
                {
                    if (!table.Columns.Contains(fb.Role) && !fb.Hide)
                    {
                        table.Columns.Add(fb.Role, fb.GetRoleType());
                    }
                }
                Services = table;
                foreach (Service service in serviceData.Services)
                {
                    DataRow dataRow = ServiceToRow(Services, service);
                    if ((dispatcher != null) && (dispatcher != Dispatcher.CurrentDispatcher))
                    {
                        await dispatcher.BeginInvoke(() => Services.Rows.Add(dataRow));
                    }
                    else
                    {
                        table.Rows.Add(dataRow);
                    }
                }
            }
        }

        internal async Task OnFromExcel()
        {
            await Task.Run(async () =>
            {
                using ExcelWrapper excelWrapper = new();
                using Workbook? wb = excelWrapper.OpenWorkbookWrapper(ExcelFile);
                serviceData = wb!.CreateFromExcel(Date.Year, Date.Quarter);

                if (serviceData != null)
                {
                    Settings.Default.Quarter = Quarter;
                    Settings.Default.Year = Year;
                    Settings.Default.BaseFile = ExcelFile;
                    Settings.Default.Save();
                    await SaveToJsonAsync();
                    await FillUI();
                    CreateMode = false;
                }
            });
        }

        internal async Task OnMerge()
        {
            if (ServiceData != null)
            {
                using Outlook.Wrapper outlookWrapper = new();
                Outlook.Account? account = outlookWrapper.OpenAccount(Settings.Default.Mailbox);
                if (account != null)
                {
                    string partial_header = $"{Year}Q{Quarter}-";
                    var mails = account.ReadMailbox(partial_header);
                    foreach (var mail in mails)
                    {
                        int pos = mail.Subject.IndexOf(partial_header);
                        string afzender = mail.Subject[(pos + partial_header.Length)..].Trim();
                        ServiceData.SetPreferencesFromMail(afzender, mail.Body);
                    }
                }
                ServiceData.FillServices();
                await SaveToJsonAsync();
                await FillUI();
            }
        }

        internal async Task OnMergeExcel()
        {
            await Task.Run(async () =>
            {
                if (serviceData == null)
                    return;
                using ExcelWrapper excelWrapper = new();
                using Workbook? wb = excelWrapper.OpenWorkbookWrapper(ExcelFile);
                ServiceData? newData = wb!.UpdateFromExcel(serviceData, Date.Year, Date.Quarter);

                if (newData != null && serviceData != null)
                {
                    await SaveToJsonAsync();
                    await FillUI();
                    CreateMode = false;
                }
            });
        }

        internal async Task OnSave()
        {
            await SaveToJsonAsync();
        }

        internal async Task OnSend()
        {
            Action<string, string, string> sendemail = SendEmail;
            await Task.Run(() =>
            {
                using Outlook.Wrapper outlookWrapper = new();
                Outlook.Account? account = outlookWrapper.OpenAccount(Settings.Default.Mailbox);
                if (account != null)
                {
                    sendemail = account.SendMail;
                }
                if (serviceData != null)
                {
                    string periode = $"{Year}Q{Quarter}";
                    serviceData.SendEmail(periode, sendemail);
                }
            });
        }

        internal void OnStart()
        {
            if (CreateMode == false)
            {
                CreateMode = true;
                return;
            }
        }

        internal async Task ReplaceSelectedService(Service service)
        {
            if (SelectedService != null)
            {
                int index = Services!.Rows.IndexOf(SelectedService.Row);
                if (SelectedService.Row.ItemArray[0] is not Service selectedService) return;
                int? serviceIndex = serviceData?.Services.IndexOf(selectedService);
                if (index == -1)
                    return;
                if (serviceIndex == null || serviceIndex == -1)
                    return;
                serviceData?.Services.RemoveAt(serviceIndex.Value);
                serviceData?.Services.Insert(serviceIndex.Value, service);
                Services.Rows.RemoveAt(index);
                Services.Rows.InsertAt(ServiceToRow(Services, service), index);
                await OnSave();
            }
        }

        internal async Task SaveToJsonAsync()
        {
            using FileStream sw = File.Create(JsonGenericFileName);
            await JsonSerializer.SerializeAsync(sw, Date, jsonOptions);
            sw.Close();
            using FileStream sw1 = File.Create(JsonSpecificFileName);
            await JsonSerializer.SerializeAsync(sw1, serviceData, jsonOptions);
            sw1.Close();
        }

        #endregion Internal Methods

        #region Private Methods

        private void LoadFromJson()
        {
            using FileStream sw = File.OpenRead(JsonGenericFileName);
            SimpleDate? date;
            try
            {
                date = JsonSerializer.Deserialize<SimpleDate>(sw, jsonOptions);
            }
            finally
            { sw.Close(); }
            if (date != null)
                this.Date = date;

            using FileStream sw1 = File.OpenRead(JsonSpecificFileName);
            serviceData = JsonSerializer.Deserialize<ServiceData>(sw1, jsonOptions);
            sw1.Close();
        }

        private void SendEmail(string email, string subject, string message)
        {
            Debug.WriteLine($"Sending email to {email}:{subject}\n{message}");
        }

        #endregion Private Methods

        #region Private Classes

        private class SimpleDate
        {

            #region Private Fields

            private uint quarter;
            private uint year;

            #endregion Private Fields

            #region Public Properties

            public uint Quarter
            {
                get => quarter;
                set
                {
                    quarter = value;
                }
            }

            public uint Year
            {
                get => year;
                set
                {
                    year = value;
                }
            }

            #endregion Public Properties

        }

        #endregion Private Classes

    }
}