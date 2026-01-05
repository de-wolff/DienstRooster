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
        #region Private Fields

        private static readonly string CommentsColumn = Settings.Default.CommentsColumn;
        private static readonly string DateColumn = Settings.Default.DateColumn;

        #endregion Private Fields

        #region Public Constructors

        public MainWindow()
        {
            ServiceMain main = new(Dispatcher);
            InitializeComponent();
            this.DataContext = main;
        }

        #endregion Public Constructors

        #region Public Methods

        public override void BeginInit()
        {
            base.BeginInit();
            if (DataContext is ServiceMain main)
            {
                main.Init();
            }
        }

        #endregion Public Methods

        #region Private Methods

        private void Add_Click(object sender, RoutedEventArgs e)
        {
            // TODO: Implement logic to add a new item to your Diensten collection
        }

        private void DataGrid_AutoGeneratingColumn(object sender, System.Windows.Controls.DataGridAutoGeneratingColumnEventArgs e)
        {
            var dtc = new DataGridBoundColumn
            {
                Header = e.Column.Header,
                Binding = new System.Windows.Data.Binding(e.PropertyName),
                CellTemplate = (DataTemplate)Application.Current.Resources["CellRoleTemplate"],
                CellEditingTemplate = (DataTemplate)Application.Current.Resources["CellEditRoleTemplate"],
                IsReadOnly = e.Column.IsReadOnly,
                CanUserReorder = e.Column.CanUserReorder,
            };
            if (e.PropertyType.Name.Equals("Service"))
            {
                if (e.Column.Header.Equals(CommentsColumn))
                {
                    dtc.CellTemplate = (DataTemplate)Application.Current.Resources["CellCommentsTemplate"];
                    dtc.CellEditingTemplate = (DataTemplate)Application.Current.Resources["CellEditCommentsTemplate"];
                }
                else if (e.Column.Header.Equals(DateColumn))
                {
                    dtc.CellTemplate = (DataTemplate)Application.Current.Resources["CellDateTemplate"];
                    dtc.CellEditingTemplate = (DataTemplate)Application.Current.Resources["CellEditDateTemplate"];
                }
            }
            e.Column = dtc;
        }

        private void Defaults_Click(object sender, RoutedEventArgs e)
        {
            var win = new UI.Views.SettingsEditor() { Owner = this };
            if (win.ShowDialog() == true)
            {
                // settings object updated in-place
            }
        }

        private void Delete_Click(object sender, RoutedEventArgs e)
        {
            if (DataContext is ServiceMain main)
            {
                main.DeleteDienst();
            }
        }

        private void FileSelect_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                FileName = "Excel", // Default file name
                DefaultExt = ".xlsx", // Default file extension
                Filter = "Excel documents (.xlsx)|*.xlsx|Excel documents with macros(*.xlsm)|*.xlsm" // Filter files by extension
            };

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
        private async void Modify_Click(object sender, RoutedEventArgs e)
        {
            var window = new ServiceEditor
            {
                Owner = this
            };
            if (DataContext is ServiceMain main)
            {
                if (main.SelectedService == null)
                    return;

                if (main.SelectedService.Row.ItemArray[0] is Service service)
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

        #endregion Private Methods
    }
}