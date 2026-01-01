using System.Windows;
using System.Windows.Controls;

namespace ServiceSchedule.UI.Views
{
    /// <summary>
    /// Interaction logic for ServiceEditor.xaml
    /// </summary>
    public partial class ServiceEditor : Window
    {
        public ServiceEditor()
        {
            InitializeComponent();
        }

        private void OK_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = true;
        }

        private void DataGrid_PreparingCellForEdit(object sender, DataGridPreparingCellForEditEventArgs e)
        {
        }
    }
}