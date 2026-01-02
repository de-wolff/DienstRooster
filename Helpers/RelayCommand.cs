using System.Windows.Input;

namespace ServiceSchedule.Helpers
{
    public class RelayCommand(Action execute, Func<bool>? canExecute) : ICommand
    {
        private readonly Action executedMethod = execute ?? throw new ArgumentNullException("execute");
        private readonly Func<bool>? canExecuteMethod = canExecute;

        public event EventHandler? CanExecuteChanged;

        public RelayCommand(Action execute) : this(execute, null)
        {
        }

        public bool CanExecute(object? parameter) => canExecuteMethod == null || canExecuteMethod();

        public void Execute(object? parameter) => executedMethod();

        public void OnCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
    }
}