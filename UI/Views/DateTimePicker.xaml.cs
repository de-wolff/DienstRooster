using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;

namespace ServiceSchedule.UI.Views
{
    /// Changes and improvements made =>
    /// 1. Removed AM/PM chooser and made time selectable from 6:00 to 18:00
    /// 2. Popup improvements
    /// 3. Added SelectedDate DependencyProperty
    ///
    /// Things that will be needed for this control to work properly (and look good :) ) =>
    /// 1. A bitmap image 32x32 added as an embedded resource
    ///
    /// Licensing =>
    /// The Code Project Open License (CPOL)
    /// http://www.codeproject.com/info/cpol10.aspx

    public partial class DateTimePicker : UserControl
    {
        #region Public Fields

        public static readonly DependencyProperty MinutenProperty = DependencyProperty.Register("Minuten",
            typeof(int), typeof(DateTimePicker), new FrameworkPropertyMetadata(0, FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, MinutenChanged));

        public static readonly DependencyProperty SelectedDateProperty = DependencyProperty.Register("SelectedDate",
            typeof(DateTime), typeof(DateTimePicker), new FrameworkPropertyMetadata(DateTime.Now, FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, SelectedDateChanged));

        public static readonly DependencyProperty SelectedDateTimeProperty = DependencyProperty.Register("SelectedDateTime",
            typeof(DateTime), typeof(DateTimePicker), new FrameworkPropertyMetadata(DateTime.Now, FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, SelectedDateTimeChanged));

        public static readonly DependencyProperty UrenProperty = DependencyProperty.Register("Uren",
            typeof(int), typeof(DateTimePicker), new FrameworkPropertyMetadata(0, FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, UrenChanged));

        #endregion Public Fields

        #region Private Fields

        private const string DateTimeFormat = "dd.MM.yyyy HH:mm";

        #endregion Private Fields

        #region Public Constructors

        public DateTimePicker()
        {
            InitializeComponent();
        }

        #endregion Public Constructors

        #region Public Properties

        public int Minuten
        {
            get => (int)GetValue(MinutenProperty);
            set => SetValue(MinutenProperty, value);
        }

        public DateTime SelectedDate
        {
            get => (DateTime)GetValue(SelectedDateProperty);
            set => SetValue(SelectedDateProperty, value);
        }
        public DateTime SelectedDateTime
        {
            get => (DateTime)GetValue(SelectedDateTimeProperty);
            set
            {
                DateTime dt = value;
                if (dt.Date != SelectedDate)
                    SelectedDate = dt.Date;
                if (dt.Minute != Minuten)
                    Minuten = dt.Minute;
                if (dt.Hour != Uren)
                    Uren = dt.Hour;
                SetValue(SelectedDateTimeProperty, dt);
            }
        }

        public int Uren
        {
            get => (int)GetValue(UrenProperty);
            set => SetValue(UrenProperty, value);
        }

        #endregion Public Properties

        #region Private Methods

        private static void MinutenChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DateTimePicker picker)
            {
                if (e.NewValue is int min)
                {
                    picker.Minuten = min;
                    var ts = new TimeSpan(picker.Uren, min, 0);
                    picker.SelectedDateTime = picker.SelectedDate + ts;
                }
            }
        }

        private static void SelectedDateChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DateTimePicker picker)
            {
                if (e.NewValue is DateTime dt)
                {
                    var ts = new TimeSpan(picker.Uren, picker.Minuten, 0);
                    picker.SelectedDateTime = dt + ts;
                }
            }
        }

        private static void SelectedDateTimeChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DateTimePicker picker)
            {
                if (e.NewValue is DateTime dt)
                {
                    picker.SelectedDate = dt.Date;
                    picker.Minuten = dt.Minute;
                    picker.Uren = dt.Hour;
                }
            }
        }
        private static void UrenChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is DateTimePicker picker)
            {
                if (e.NewValue is int uren)
                {
                    picker.Uren = uren;
                    var ts = new TimeSpan(uren, picker.Minuten, 0);
                    picker.SelectedDateTime = picker.SelectedDate + ts;
                }
            }
        }

        private void CalDisplay_PreviewMouseUp(object sender, MouseButtonEventArgs e)
        {   // that it's not necessary to click twice after opening the calendar  https://stackoverflow.com/q/6024372
            if (Mouse.Captured is CalendarItem)
            {
                Mouse.Capture(null);
            }
        }

        #endregion Private Methods

    }
}