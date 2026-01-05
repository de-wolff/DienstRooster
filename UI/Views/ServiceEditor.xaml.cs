using System.Windows;
using System.Windows.Controls;

namespace ServiceSchedule.UI.Views
{
    /// <summary>
    /// Interaction logic for ServiceEditor.xaml
    /// </summary>
    public partial class ServiceEditor : Window
    {
        #region Public Constructors

        public ServiceEditor()
        {
            InitializeComponent();
        }

        #endregion Public Constructors

        #region Private Methods

        private void DataGrid_PreparingCellForEdit(object sender, DataGridPreparingCellForEditEventArgs e)
        {
        }

        private void OK_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = true;
        }

        #endregion Private Methods
    }
}