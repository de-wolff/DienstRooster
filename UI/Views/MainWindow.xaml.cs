using ServiceSchedule.Helpers;
using ServiceSchedule.Model;
using System.Windows;

namespace ServiceSchedule.UI.Views
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow
    {
        private static readonly string CommentsColumn = Settings.Default.CommentsColumn;
        private static readonly string DateColumn = Settings.Default.DateColumn;

        public MainWindow()
        {
            ServiceMain main = new ServiceMain(Dispatcher);
            InitializeComponent();
            this.DataContext = main;
        }

        public override void BeginInit()
        {
            base.BeginInit();
            if (DataContext is ServiceMain main)
            {
                main.Init();
            }
        }

        private void FileSelect_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog();
            dialog.FileName = "Excel"; // Default file name
            dialog.DefaultExt = ".xlsx"; // Default file extension
            dialog.Filter = "Excel documents (.xlsx)|*.xlsx|Excel documents with macros(*.xlsm)|*.xlsm"; // Filter files by extension

            // Show open file dialog box
            bool? result = dialog.ShowDialog();

            // Process open file dialog box results
            if (result == true)
            {
                // Open document
                if (DataContext is ServiceMain main)
                {
                    main.ExcelFile = dialog.FileName;
                }
            }
        }

        private void DataGrid_AutoGeneratingColumn(object sender, System.Windows.Controls.DataGridAutoGeneratingColumnEventArgs e)
        {
            string celleditname = $"CellEdit{e.PropertyType.Name}Template";
            var dtc = new DataGridBoundColumn
            {
                Header = e.Column.Header,
                Binding = new System.Windows.Data.Binding(e.PropertyName),
                CellTemplate = (DataTemplate)Resources["CellTemplate"],
                CellEditingTemplate = (DataTemplate)Resources[celleditname],
                IsReadOnly = e.Column.IsReadOnly,
                CanUserReorder = e.Column.CanUserReorder,
            };
            if (e.PropertyType.Name.Equals("Service"))
            {
                if (e.Column.Header.Equals(CommentsColumn))
                {
                    dtc.CellTemplate = (DataTemplate)Resources["CellCommentsTemplate"];
                    dtc.CellEditingTemplate = (DataTemplate)Resources["CellEditCommentsTemplate"];
                }
                else if (e.Column.Header.Equals(DateColumn))
                {
                    dtc.CellTemplate = (DataTemplate)Resources["CellDateTemplate"];
                    dtc.CellEditingTemplate = (DataTemplate)Resources["CellEditDateTemplate"];
                }
            }
            e.Column = dtc;
        }

        private void Add_Click(object sender, RoutedEventArgs e)
        {
            // TODO: Implement logic to add a new item to your Diensten collection
        }

        private void Delete_Click(object sender, RoutedEventArgs e)
        {
            if (DataContext is ServiceMain main)
            {
                main.DeleteDienst();
            }
        }

        private async void Modify_Click(object sender, RoutedEventArgs e)
        {
            var window = new ServiceEditor();
            window.Owner = this;
            if (DataContext is ServiceMain main)
            {
                if (main.SelectedService == null)
                    return;

                var service = main.SelectedService.Row.ItemArray[0] as Service;
                if (service != null)
                {
                    service.ServiceDataRoles = main.ServiceData?.Roles;
                    var clone = service.Clone();
                    window.DataContext = clone;
                    if (window.ShowDialog() == true)
                    {
                        await main.ReplaceSelectedService(clone);
                    }
                }
            }
        }

        private void Defaults_Click(object sender, RoutedEventArgs e)
        {
            var appDefaults = Settings.Default;
            var win = new UI.Views.SettingsEditor() { Owner = this };
            if (win.ShowDialog() == true)
            {
                // settings object updated in-place
            }
        }
    }
}