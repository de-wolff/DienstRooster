namespace ServiceSchedule.Helpers
{
    public class Container<T>
    {
        #region Private Fields

        private readonly int _Index;

        private readonly Action<T, T> _OnModify;

        private readonly List<T> _Parent;

        private T _Value;

        #endregion Private Fields

        #region Private Constructors

        private Container(T value, List<T> parent, Action<T, T> onModify, int index)
        {
            _Value = value;
            _Parent = parent;
            _Index = index;
            _OnModify = onModify;
        }

        #endregion Private Constructors

        #region Public Properties

        public T Value
        {
            get => _Value;
            set
            {
                T oldvalue = _Value;
                T newvalue = value;
                _Value = value;
                _Parent[_Index] = value;
                _OnModify(oldvalue, newvalue);
            }
        }

        #endregion Public Properties

        #region Public Methods

        public static List<Container<T>> FromList(List<T> list, Action<T, T> onModify)
        {
            var result = new List<Container<T>>();
            int index = 0;
            foreach (var item in list)
            {
                result.Add(new Container<T>(item, list, onModify, index++));
            }
            return result;
        }

        public override string ToString()
        {
            return _Value?.ToString() ?? string.Empty;
        }

        #endregion Public Methods
    }
}