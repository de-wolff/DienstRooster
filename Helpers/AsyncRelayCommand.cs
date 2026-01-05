using System.Windows.Input;

namespace ServiceSchedule.Helpers
{
    /// <summary>
    /// Represents an <see cref="ICommand"/> implementation that executes an asynchronous operation and manages its
    /// execution state.
    /// </summary>
    /// <remarks><para> <b>AsyncRelayCommand</b> enables binding asynchronous methods to UI elements in MVVM
    /// scenarios, allowing commands to be executed asynchronously while supporting command enabling/disabling logic.
    /// </para> <para> Use this class to encapsulate asynchronous operations that can be triggered from the UI, such as
    /// button clicks, while ensuring that the UI remains responsive. </para> <para> The command's ability to execute
    /// can be controlled by providing a <c>canExecute</c> delegate. To notify the UI of changes in the command's
    /// executability, call <see cref="OnCanExecuteChanged"/>. </para> <para> Exceptions thrown by the asynchronous
    /// operation are not observed on the calling thread and may result in unhandled exceptions. Consider handling
    /// exceptions within the provided asynchronous delegate. </para></remarks>
    /// <remarks>
    /// Initializes a new instance of the <see cref="AsyncRelayCommand"/> class with the specified asynchronous
    /// execute action and an optional predicate to determine whether the command can execute.
    /// </remarks>
    /// <param name="execute">The asynchronous action to execute when the command is invoked. Cannot be <c>null</c>.</param>
    /// <param name="canExecute">An optional predicate that determines whether the command can execute. If <see langword="null"/>, the
    /// command is always considered executable.</param>
    /// <exception cref="ArgumentNullException">Thrown if <paramref name="execute"/> is <see langword="null"/>.</exception>
    internal class AsyncRelayCommand(Func<Task> execute, Func<bool>? canExecute) : ICommand
    {
        #region Private Fields

        private readonly Func<bool>? canExecuteMethod = canExecute;
        private readonly Func<Task> executedMethod = execute ?? throw new ArgumentNullException("execute");

        #endregion Private Fields

        #region Public Constructors

        /// <summary>
        /// Initializes a new instance of the <see cref="AsyncRelayCommand"/> class with the specified asynchronous
        /// execute action.
        /// </summary>
        /// <remarks>Use this constructor when the command is always enabled. To specify a condition for
        /// when the command can execute, use the constructor that accepts a <c>canExecute</c> delegate.</remarks>
        /// <param name="execute">The asynchronous action to execute when the command is invoked. Cannot be <see langword="null"/>.</param>
        public AsyncRelayCommand(Func<Task> execute) : this(execute, null)
        {
        }

        #endregion Public Constructors

        #region Public Events

        public event EventHandler? CanExecuteChanged;

        #endregion Public Events

        #region Public Methods

        /// <summary>
        /// Determines whether the command can execute in its current state.
        /// </summary>
        /// <param name="parameter">An optional parameter used by the command. This value is not used in the default implementation.</param>
        /// <returns><see langword="true"/> if the command can execute; otherwise, <see langword="false"/>.</returns>
        public bool CanExecute(object? parameter) => canExecuteMethod == null || canExecuteMethod();

        /// <summary>
        /// Executes the associated command logic asynchronously.
        /// </summary>
        /// <remarks>This method initiates the command's execution and returns immediately without waiting
        /// for completion.  Exceptions thrown during execution are not propagated to the caller and may result in
        /// unobserved exceptions.  Use with caution in scenarios where exception handling or completion tracking is
        /// required.</remarks>
        /// <param name="parameter">An optional parameter to be passed to the command. This value may be <see langword="null"/>.</param>
        public async void Execute(object? parameter) => await executedMethod();

        /// <summary>
        /// Raises the <see cref="CanExecuteChanged"/> event to indicate that the ability of the command to execute has
        /// changed.
        /// </summary>
        /// <remarks>Call this method when the conditions that determine whether the command can execute
        /// may have changed.  Subscribers to the <see cref="CanExecuteChanged"/> event will be notified so they can
        /// update their UI or logic accordingly.</remarks>
        public void OnCanExecuteChanged() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);

        #endregion Public Methods
    }
}