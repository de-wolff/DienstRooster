using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;

namespace ServiceSchedule.UI.Views
{
    public partial class SettingsEditor : Window
    {
        #region Private Fields

        private static readonly JsonSerializerOptions jsonOptions = new() { WriteIndented = true };
        private readonly List<PropertyEditor> _editors = [];
        private readonly object _settings = Settings.Default;

        #endregion Private Fields

        #region Public Constructors

        public SettingsEditor()
        {
            InitializeComponent();
            BuildEditors();
        }

        #endregion Public Constructors

        #region Private Methods

        private static FrameworkElement CreateEditor(Type t, object? value)
        {
            if (t == typeof(bool))
            {
                return new CheckBox { IsChecked = (bool?)(value ?? false), Margin = new Thickness(0, 0, 0, 6) };
            }

            if (t == typeof(string))
            {
                var tb = new TextBox { Text = value as string ?? string.Empty, MinWidth = 420, AcceptsReturn = ((value as string)?.Contains('\n') ?? false), Height = ((value as string)?.Contains('\n') ?? false) ? 120 : double.NaN };
                return tb;
            }

            if (t == typeof(int) || t == typeof(int?) || t == typeof(uint) || t == typeof(uint?) || t == typeof(double) || t == typeof(double?))
            {
                return new TextBox { Text = value?.ToString() ?? string.Empty, MinWidth = 200, Margin = new Thickness(0, 0, 0, 6) };
            }

            if (t == typeof(TimeSpan))
            {
                return new TextBox { Text = value is TimeSpan ts ? ts.ToString() : string.Empty, MinWidth = 200, Margin = new Thickness(0, 0, 0, 6) };
            }

            // fallback: JSON viewer/editor
            var json = JsonSerializer.Serialize(value, jsonOptions);
            return new TextBox { Text = json, AcceptsReturn = true, Height = 120, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, MinWidth = 420 };
        }

        private static object? ReadValueFromEditor(Type targetType, FrameworkElement editor)
        {
            if (editor is CheckBox cb) return cb.IsChecked ?? false;
            if (editor is TextBox tb)
            {
                var text = tb.Text;
                if (targetType == typeof(string)) return text;
                if (targetType == typeof(int) || targetType == typeof(int?)) return int.TryParse(text, out var i) ? i : 0;
                if (targetType == typeof(uint) || targetType == typeof(uint?)) return uint.TryParse(text, out var ui) ? ui : 0u;
                if (targetType == typeof(double) || targetType == typeof(double?)) return double.TryParse(text, out var d) ? d : 0.0;
                if (targetType == typeof(TimeSpan)) return TimeSpan.TryParse(text, out var ts) ? ts : TimeSpan.Zero;

                // fallback: try JSON deserialization into target type
                try { return JsonSerializer.Deserialize(text, targetType); } catch { return text; }
            }

            return null;
        }

        private static void SetEditorValue(FrameworkElement editor, object? value)
        {
            if (editor is CheckBox cb) cb.IsChecked = (bool?)(value ?? false);
            else if (editor is TextBox tb) tb.Text = value?.ToString() ?? string.Empty;
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void BtnReset_Click(object sender, RoutedEventArgs e)
        {
            // restore editor control values to original snapshot
            foreach (var ed in _editors)
            {
                if (ed.Editor != null)
                    SetEditorValue(ed.Editor, ed.OriginalValue);
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            foreach (var ed in _editors)
            {
                try
                {
                    if (ed.Editor == null || ed.Property == null)
                        continue;
                    var newVal = ReadValueFromEditor(ed.Property.PropertyType, ed.Editor);
                    if (ed.Property.CanWrite)
                    {
                        ed.Property.SetValue(_settings, newVal);
                    }
                }
                catch
                {
                    // ignore individual parse errors; you can add validation here
                }
            }

            try
            {
                // Persist user-scoped settings
                Settings.Default.Save();
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Failed to save settings: " + ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BuildEditors()
        {
            FieldsPanel.Children.Clear();
            var type = _settings.GetType();
            foreach (var prop in type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            {
                // skip indexers (properties that require index parameters)
                if (prop.GetIndexParameters().Length != 0) continue;

                if (!prop.CanRead || !prop.CanWrite) continue;

                var label = new TextBlock { Text = prop.Name, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 6, 0, 2) };
                FieldsPanel.Children.Add(label);

                var value = prop.GetValue(_settings);
                FrameworkElement editor = CreateEditor(prop.PropertyType, value);
                editor.Tag = prop.Name;
                FieldsPanel.Children.Add(editor);

                _editors.Add(new PropertyEditor { Property = prop, Editor = editor, OriginalValue = value });
            }
        }

        #endregion Private Methods

        #region Private Classes

        private sealed class PropertyEditor
        {
            #region Public Fields

            public FrameworkElement? Editor;
            public object? OriginalValue;
            public PropertyInfo? Property;

            #endregion Public Fields
        }

        #endregion Private Classes
    }
}