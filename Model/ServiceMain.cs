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
        private static readonly string DateColumn = Settings.Default.DateColumn;
        private static readonly string CommentsColumn = Settings.Default.CommentsColumn;

        private string? mExcelFile;
        private bool createMode = false;
        private ServiceData? serviceData;
        private readonly Dispatcher? dispatcher;

        public ICommand CmdSend
        { get { return new AsyncRelayCommand(OnSend); } }

        public ICommand CmdSave
        { get { return new AsyncRelayCommand(OnSave); } }

        public ICommand CmdStart
        { get { return new RelayCommand(OnStart); } }

        public ICommand CmdMerge
        { get { return new AsyncRelayCommand(OnMerge); } }
        public ICommand CmdFromExcel
        { get { return new AsyncRelayCommand(OnFromExcel); } }
        public ICommand CmdMergeExcel
        { get { return new AsyncRelayCommand(OnMergeExcel); } }
        public ICommand CmdCreateDocument
        { get { return new AsyncRelayCommand(OnCreateDocument); } }

        [JsonIgnore]
        public string TextButtonNew { get; init; } = Settings.Default.ButtonNew;

        [JsonIgnore]
        public string TextButtonSendEmail { get; init; } = Settings.Default.ButtonSendEmail;

        [JsonIgnore]
        public string TextButtonFillSchedule { get; init; } = Settings.Default.ButtonFillSchedule;

        [JsonIgnore]
        public string TextButtonCreateExcel { get; init; } = Settings.Default.ButtonCreateExcel;

        public string TextQuarter { get; init; } = Settings.Default.TextQuarter;
        public string TextYear { get; init; } = Settings.Default.TextYear;
        public string TextFile { get; init; } = Settings.Default.TextFile;

        [JsonIgnore]
        public DataTable Services { get; set; } = new DataTable();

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

        private DataRowView? _selectedService;

        private static readonly JsonSerializerOptions jsonOptions = new()
        {
            WriteIndented = true,
            ReferenceHandler = ReferenceHandler.Preserve
        };

        public event PropertyChangedEventHandler? PropertyChanged;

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

        public uint Year
        { get => Date.Year; set => Date.Year = value; }

        public uint Quarter { get => Date.Quarter; set => Date.Quarter = value; }
        public string Title { get { return Path.GetFileNameWithoutExtension(JsonSpecificFileName); } }

        private class SimpleDate
        {
            private uint quarter;
            private uint year;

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
        }

        private SimpleDate Date { get; set; } = new SimpleDate();

        public ServiceData? ServiceData { get => serviceData; set => serviceData = value; }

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
        internal async Task  AddServiceColumn(DataTable table, string? columnName, Type type)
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
        internal async Task FillUI()
        {
            DataTable table = new();

            if (serviceData != null)
            {
                if (!table.Columns.Contains(DateColumn))
                {
//                    await AddServiceColumn(table, DateColumn, typeof(Service));
                    table.Columns.Add(DateColumn, typeof(Service));
                }
                if (!table.Columns.Contains(CommentsColumn))
                {
//                    await AddServiceColumn(table, CommentsColumn, typeof(Service));
                    table.Columns.Add(CommentsColumn, typeof(Service));
                }
                var roles = serviceData.Roles as IEnumerable<RoleDescription>;
                foreach (RoleDescription fb in roles.Reverse())
                {
                    if (!table.Columns.Contains(fb.Role) && !fb.Hide)
                    {
                        table.Columns.Add(fb.Role, fb.GetRoleType());
//                        await AddServiceColumn(table, fb.Role, fb.GetRoleType());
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

        private void SendEmail(string email, string subject, string message)
        {
            Debug.WriteLine($"Sending email to {email}:{subject}\n{message}");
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

        internal async Task SaveToJsonAsync()
        {
            using FileStream sw = File.Create(JsonGenericFileName);
            await JsonSerializer.SerializeAsync(sw, Date, jsonOptions);
            sw.Close();
            using FileStream sw1 = File.Create(JsonSpecificFileName);
            await JsonSerializer.SerializeAsync(sw1, serviceData, jsonOptions);
            sw1.Close();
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
        internal void OnStart()
        {
            if (CreateMode == false)
            {
                CreateMode = true;
                return;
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

        internal async Task OnSave()
        {
            await SaveToJsonAsync();
        }
    }
}

