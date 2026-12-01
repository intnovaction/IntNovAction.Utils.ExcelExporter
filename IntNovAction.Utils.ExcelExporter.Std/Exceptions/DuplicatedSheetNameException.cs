using System;

namespace IntNovAction.Utils.ExcelExporter.Exceptions
{
    public class DuplicatedSheetNameException : ApplicationException
    {
        public DuplicatedSheetNameException() : base()
        {
        }

        public DuplicatedSheetNameException(string sheetName)
            : base($"There is more than one sheet named '{sheetName}'.")
        {
            DuplicatedName = sheetName;
        }

        public String DuplicatedName { get; set; }
    }
}