using System.Globalization;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;

namespace ServiceSchedule.Helpers
{
    public class BooleanToVisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, string language) =>
            Convert(value, targetType, parameter);

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
            Convert(value, targetType, parameter);

        public object Convert(object value, Type targetType, object parameter) =>
            (bool)value ? Visibility.Visible : Visibility.Collapsed;

        public object ConvertBack(object value, Type targetType, object parameter, string language) =>
            ConvertBack(value, targetType, parameter);

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
            ConvertBack(value, targetType, parameter);

        public object ConvertBack(object value, Type targetType, object parameter) =>
            (Visibility)value == Visibility.Visible;
    }

    public class BooleanToInvisibilityConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, string language) =>
            Convert(value, targetType, parameter);

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
            Convert(value, targetType, parameter);

        public object Convert(object value, Type targetType, object parameter) =>
            (bool)value ? Visibility.Collapsed : Visibility.Visible;

        public object ConvertBack(object value, Type targetType, object parameter, string language) =>
            ConvertBack(value, targetType, parameter);

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
            ConvertBack(value, targetType, parameter);

        public object ConvertBack(object value, Type targetType, object parameter) =>
            (Visibility)value == Visibility.Collapsed;
    }

    [ValueConversion(typeof(bool), typeof(bool))]
    public class InvertBoolConverter : IValueConverter
    {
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
    }

    [ValueConversion(typeof(bool), typeof(SolidColorBrush))]
    public class BooleanToColorConverter : IValueConverter
    {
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
    }
}