using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace ServiceSchedule.Helpers
{
    internal class DataGridBoundColumn : DataGridTemplateColumn
    {
        #region Public Properties

        public BindingBase? Binding { get; set; }

        #endregion Public Properties

        #region Protected Methods

        protected override FrameworkElement GenerateEditingElement(DataGridCell cell, object dataItem)
        {
            var element = base.GenerateEditingElement(cell, dataItem);
            if (element != null && Binding != null)
                element.SetBinding(ContentPresenter.ContentProperty, Binding);
            return element!;
        }

        protected override FrameworkElement GenerateElement(DataGridCell cell, object dataItem)
        {
            var element = base.GenerateElement(cell, dataItem);
            if (element != null && Binding != null)
                element.SetBinding(ContentPresenter.ContentProperty, Binding);
            return element!;
        }

        #endregion Protected Methods
    }
}