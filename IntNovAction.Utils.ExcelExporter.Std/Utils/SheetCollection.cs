using IntNovAction.Utils.ExcelExporter.Configurators;
using IntNovAction.Utils.ExcelExporter.Exceptions;
using System;
using System.Collections.Generic;
using System.Linq;

namespace IntNovAction.Utils.ExcelExporter.Utils
{
    /// <summary>
    /// La colección de hojas dentro del excel
    /// </summary>
    internal class SheetCollection : List<SheetConfiguratorBase>
    {
        /// <summary>
        /// Añade una hoja con datos
        /// </summary>
        /// <param name="sheetConfigurator">El configurador de la hoja</param>
        public new void Add(SheetConfiguratorBase sheetConfigurator)
        {
            // Excel no distingue mayúsculas en los nombres de hoja.
            // Las hojas sin nombre no se comprueban: se les asigna uno al generar el libro
            if (!string.IsNullOrWhiteSpace(sheetConfigurator._name)
                && this.Any(p => string.Equals(p._name, sheetConfigurator._name, StringComparison.OrdinalIgnoreCase)))
            {
                throw new DuplicatedSheetNameException(sheetConfigurator._name);
            }

            base.Add(sheetConfigurator);
        }
    }
}