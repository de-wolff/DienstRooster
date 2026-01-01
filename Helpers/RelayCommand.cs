using System.Windows.Input;

namespace ServiceSchedule.Helpers
{
    public class RelayCommand : ICommand
    {
        private readonly Action executedMethod;
        private readonly Func<bool>? canExecuteMethod;

        public event EventHandler? CanExecuteChanged;

        public RelayCommand(Action execute) : this(execute, null)
        {
        }

        public RelayCommand(Action execute, Func<bool>? canExecute)
        {
            executedMethod = execute ?? throw new ArgumentNullException("execute");
            canExecuteMethod = canExecute;
        }

        public bool CanExecute(object? parameter) => canExecuteMethod == null || canExecuteMethod();

        public void Execute(object? parameter) => executedMethod();

        public void OnCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
    }
}