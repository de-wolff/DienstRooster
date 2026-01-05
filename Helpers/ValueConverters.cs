using System.Globalization;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;

namespace ServiceSchedule.Helpers
{
    [ValueConversion(typeof(bool), typeof(SolidColorBrush))]
    public class BooleanToColorConverter : IValueConverter
    {

        #region Public Methods

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if ((bool)value)
            {
                return new SolidColorBrush(Colors.Red);
            }
            return new SolidColorBrush(Colors.Black);
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            return (bool)value;
        }

        #endregion Public Methods

    }

    public class BooleanToInvisibilityConverter : IValueConverter
    {

        #region Public Methods

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
            Convert(value);

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
            ConvertBack(value);

        #endregion Public Methods

        #region Private Methods

        static object Convert(object value) =>
                            (bool)value ? Visibility.Collapsed : Visibility.Visible;
        static object ConvertBack(object value) =>
            (Visibility)value == Visibility.Collapsed;

        #endregion Private Methods

    }

    public class BooleanToVisibilityConverter : IValueConverter
    {

        #region Public Methods

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
            Convert(value);

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
            ConvertBack(value);

        #endregion Public Methods

        #region Private Methods

        static object Convert(object value) =>
                            (bool)value ? Visibility.Visible : Visibility.Collapsed;
        static object ConvertBack(object value) =>
            (Visibility)value == Visibility.Visible;

        #endregion Private Methods

    }
    [ValueConversion(typeof(bool), typeof(bool))]
    public class InvertBoolConverter : IValueConverter
    {

        #region Public Methods

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (targetType != typeof(bool))
                throw new InvalidOperationException("The target must be a boolean");

            return !(bool)value;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (targetType != typeof(bool))
                throw new InvalidOperationException("The target must be a boolean");

            return !(bool)value;
        }

        #endregion Public Methods

    }
}