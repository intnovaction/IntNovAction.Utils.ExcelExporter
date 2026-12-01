using System;

namespace IntNovAction.Utils.ExcelExporter.Exceptions
{
    public class DuplicatedColumnTitleException : ApplicationException
    {
        public DuplicatedColumnTitleException() : base()
        {
        }

        public DuplicatedColumnTitleException(string columnName)
            : base($"There is more than one column with the title '{columnName}' in the same sheet.")
        {
            DuplicatedTitle = columnName;
        }

        public String DuplicatedTitle { get; set; }
    }
}