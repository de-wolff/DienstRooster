using System.Windows.Input;

namespace ServiceSchedule.Helpers
{
    public class RelayCommand(Action execute, Func<bool>? canExecute) : ICommand
    {
        #region Private Fields

        private readonly Func<bool>? canExecuteMethod = canExecute;
        private readonly Action executedMethod = execute ?? throw new ArgumentNullException("execute");

        #endregion Private Fields

        #region Public Constructors

        public RelayCommand(Action execute) : this(execute, null)
        {
        }

        #endregion Public Constructors

        #region Public Events

        public event EventHandler? CanExecuteChanged;

        #endregion Public Events

        #region Public Methods

        public bool CanExecute(object? parameter) => canExecuteMethod == null || canExecuteMethod();

        public void Execute(object? parameter) => executedMethod();

        public void OnCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);

        #endregion Public Methods
    }
}