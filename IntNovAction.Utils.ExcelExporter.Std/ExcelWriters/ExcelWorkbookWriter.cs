using ClosedXML.Excel;
using System;
using System.IO;
using System.Linq;

namespace IntNovAction.Utils.ExcelExporter.ExcelWriters
{
    public class ExcelFileWriter
    {
        public byte[] Export(Exporter exporter)
        {
            using (var workbook = exporter._existingFileStream != null
                ? new XLWorkbook(exporter._existingFileStream)
                : new XLWorkbook())
            {
                // OrderBy es estable: a igualdad de orden se respeta el orden en el que se añadieron
                var orderedSheets = exporter._sheets.OrderBy(p => p._order).ToList();

                for (int position = 0; position < orderedSheets.Count; position++)
                {
                    orderedSheets[position].WriteTo(workbook, position);
                }

                workbook.Properties.Created = DateTime.Now;
                workbook.Properties.Comments = "Created with IntNovAction ExcelExporter";

                using (var ms = new MemoryStream())
                {
                    workbook.CalculationOnSave = false;
                    workbook.FullCalculationOnLoad = true;
                    workbook.SaveAs(ms);
                    return ms.ToArray();
                }
            }
        }
    }
}
