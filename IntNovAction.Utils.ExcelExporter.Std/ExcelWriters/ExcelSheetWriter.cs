using ClosedXML.Excel;
using IntNovAction.Utils.ExcelExporter.Configurators;
using System;
using System.Collections.Generic;
using System.Linq;

namespace IntNovAction.Utils.ExcelExporter.ExcelWriters
{
    internal class ExcelSheetGenerator<TDataItem>
    {
        /// <summary>
        /// Escribe la hoja en el libro
        /// </summary>
        /// <param name="workbook">El libro</param>
        /// <param name="sheetConfig">Configuración de la hoja</param>
        /// <param name="position">Posición (base 0) de la hoja en el libro. Si ya existe una hoja en esa posición (plantilla) se reutiliza</param>
        public void WriteSheet(XLWorkbook workbook, SheetConfigurator<TDataItem> sheetConfig, int position)
        {
            var columns = sheetConfig._columnsConfig.GetColumns();

            // Materializamos los datos una sola vez: si nos pasan una consulta LINQ / EF
            // no queremos ejecutarla una vez por fila
            var data = sheetConfig._data == null
                ? new List<TDataItem>()
                : sheetConfig._data as IList<TDataItem> ?? sheetConfig._data.ToList();

            var worksheet = GetOrAddWorksheet(workbook, sheetConfig._name, position);

            var initRow = sheetConfig._initialRow;
            var initColumn = sheetConfig._initialColumn;
            var lastColumn = initColumn + Math.Max(columns.Count, 1) - 1;

            if (sheetConfig._title != null)
            {
                var cell = worksheet.Cell(initRow, initColumn);
                cell.SetValue(sheetConfig._title._TitleText ?? sheetConfig._name);

                if (sheetConfig._applyDefaultStyle)
                {
                    ApplyTitleDefaultStyle(cell);
                }

                if (sheetConfig._title._Format != null)
                {
                    ApplyFormat(cell.Style, sheetConfig._title._Format);
                }

                initRow++;
            }

            // Textos de la cabecera (si es necesario)
            if (!sheetConfig._hideColumnHeaders)
            {
                for (var index = 0; index < columns.Count; index++)
                {
                    var columnToDisplay = columns[index];

                    var cell = worksheet.Cell(initRow, initColumn + index);
                    cell.Value = columnToDisplay._columnHeaderFormat._text;

                    if (sheetConfig._applyDefaultStyle)
                    {
                        ApplyHeaderCellDefaultStyle(cell);
                    }
                    if (columnToDisplay._columnHeaderFormat._Format != null)
                    {
                        ApplyFormat(cell.Style, columnToDisplay._columnHeaderFormat._Format);
                    }
                }

                initRow++;
            }

            var firstRowWithData = initRow;
            var lastRowWithData = firstRowWithData + data.Count - 1;

            // Formato de las columnas (antes que el de las filas, que tiene prioridad)
            for (var index = 0; index < columns.Count; index++)
            {
                var columnToDisplay = columns[index];
                if (columnToDisplay._columnFormat != null)
                {
                    var columnToFormat = worksheet.Column(initColumn + index);
                    ApplyFormat(columnToFormat, firstRowWithData, lastRowWithData, columnToDisplay._columnFormat);
                }
            }

            var row = firstRowWithData;
            foreach (var rowDataItem in data)
            {
                for (var index = 0; index < columns.Count; index++)
                {
                    var cell = worksheet.Cell(row, initColumn + index);
                    var excelColumn = columns[index];

                    var value = excelColumn.Expression == null
                        ? excelColumn.PropertyInfo.GetValue(rowDataItem)
                        : excelColumn.Expression.Invoke(rowDataItem);

                    cell.Value = XLCellValue.FromObject(value);
                }

                FormatRow(worksheet.Row(row), rowDataItem, sheetConfig);
                row++;
            }

            foreach (var customCell in sheetConfig._customCells)
            {
                var cell = worksheet.Cell(customCell.Row, customCell.Column);
                cell.Value = XLCellValue.FromObject(customCell.Value);

                if (customCell.Format != null)
                {
                    ApplyFormat(cell.Style, customCell.Format);
                }
            }

            if (sheetConfig._fitInOnePage)
            {
                // Si no hay datos, el área de impresión llega hasta la última fila escrita (título / cabecera)
                var lastPrintRow = Math.Max(lastRowWithData, Math.Max(firstRowWithData - 1, sheetConfig._initialRow));

                worksheet.PageSetup.PrintAreas.Add(sheetConfig._initialRow, sheetConfig._initialColumn, lastPrintRow, lastColumn);
                worksheet.PageSetup.FitToPages(1, 1);
            }
        }

        /// <summary>
        /// Devuelve la hoja que ocupa la posición indicada (plantillas) o crea una nueva
        /// </summary>
        private static IXLWorksheet GetOrAddWorksheet(XLWorkbook workbook, string name, int position)
        {
            if (position < workbook.Worksheets.Count)
            {
                return workbook.Worksheets.ElementAt(position);
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                // ClosedXML no admite hojas sin nombre: generamos uno libre
                var sheetNumber = position + 1;
                do
                {
                    name = $"Sheet{sheetNumber++}";
                }
                while (workbook.Worksheets.Contains(name));
            }

            return workbook.Worksheets.Add(name);
        }

        /// <summary>
        /// Aplica un formato a una columna de datos
        /// </summary>
        /// <param name="column">La columna (para poner el ancho)</param>
        /// <param name="firstRow">Primera fila con datos</param>
        /// <param name="lastRow">Última fila con datos</param>
        /// <param name="configurator">El formato</param>
        private void ApplyFormat(IXLColumn column, int firstRow, int lastRow, ColumnDataFormatConfigurator configurator)
        {
            if (configurator._width.HasValue)
            {
                column.Width = configurator._width.Value;
            }

            if (lastRow < firstRow)
            {
                // No hay datos
                return;
            }

            var range = column.Cells(firstRow, lastRow);

            ApplyFormat(range.Style, configurator);
        }

        private void ApplyFormat(IXLStyle style, FormatConfigurator configurator)
        {
            if (configurator._bold)
            {
                style.Font.Bold = true;
            }
            if (configurator._underline)
            {
                style.Font.Underline = XLFontUnderlineValues.Single;
            }
            if (configurator._italic)
            {
                style.Font.Italic = true;
            }

            if (configurator._color != null)
            {
                style.Font.FontColor = XLColor.FromArgb(configurator._color.Red, configurator._color.Green, configurator._color.Blue);
            }

            if (configurator._backcolor != null)
            {
                style.Fill.BackgroundColor = XLColor.FromArgb(configurator._backcolor.Red, configurator._backcolor.Green, configurator._backcolor.Blue);
            }

            if (configurator._fontSize.HasValue)
            {
                style.Font.FontSize = configurator._fontSize.Value;
            }

            if (configurator._bottomBorder)
            {
                style.Border.BottomBorder = XLBorderStyleValues.Medium;
            }
        }

        private void FormatRow(IXLRow excelRow, TDataItem data, SheetConfigurator<TDataItem> configurator)
        {
            foreach (var rule in configurator._rowFormatRules)
            {
                if (rule.Item1(data))
                {
                    ApplyFormat(excelRow.Style, rule.Item2);
                }
            }
        }

        #region Default Style Formatters

        private void ApplyHeaderCellDefaultStyle(IXLCell cell)
        {
            ApplyFormat(cell.Style, Utils.DefaultStyles.GetHeadersDefaultStyle());
        }

        private void ApplyTitleDefaultStyle(IXLCell cell)
        {
            ApplyFormat(cell.Style, Utils.DefaultStyles.GetTitleDefaultStyle());
        }

        #endregion Default Style Formatters
    }
}
