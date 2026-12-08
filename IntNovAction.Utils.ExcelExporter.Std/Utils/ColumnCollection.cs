using IntNovAction.Utils.ExcelExporter.Configurators;
using IntNovAction.Utils.ExcelExporter.Exceptions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;

namespace IntNovAction.Utils.ExcelExporter.Utils
{
    /// <summary>
    /// La colección de columnas dentro de una hoja
    /// </summary>
    public class ColumnCollection<TDataItem>
    {
        private List<ColumnConfigurator<TDataItem>> _columnCol;

        public ColumnCollection()
        {
            _columnCol = new List<ColumnConfigurator<TDataItem>>();

            var type = typeof(TDataItem);
            // Solo propiedades de instancia con getter público y sin parámetros (se excluyen indexadores y estáticas)
            var allProps = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.GetGetMethod() != null && p.GetIndexParameters().Length == 0);
            foreach (var prop in allProps)
            {
                var dataItem = ReflectionHelper<TDataItem>.GetColumnFromPropertyInfo(prop);
                AddColumn(dataItem);
            }
            // Primero las que tienen Display(Order); el resto, en el orden en que están declaradas
            // (OrderBy es estable)
            _columnCol = _columnCol.OrderBy(p => p._orderFromMetadata).ToList();
        }

        /// <summary>
        /// Añade una columna
        /// </summary>
        /// <typeparam name="TProp"></typeparam>
        /// <param name="expression">Expresión lambda con la propiedad que se pintará en la columna</param>
        /// <returns></returns>
        public ColumnConfigurator<TDataItem> AddColumn<TProp>(Expression<Func<TDataItem, TProp>> expression)
        {
            PropertyInfo propertyInfo = ExtractPropertyInfoFromExpression(expression);

            var columnConfigurator = ReflectionHelper<TDataItem>.GetColumnFromPropertyInfo(propertyInfo);

            _columnCol.Add(columnConfigurator);

            return columnConfigurator;
        }

        /// <summary>
        /// Añade una columna calculada a partir de una función sobre cada elemento
        /// </summary>
        /// <param name="expr">Función que devuelve el valor de la celda para cada elemento</param>
        /// <param name="title">Título de la cabecera de la columna</param>
        /// <returns>El configurador de la columna, para seguir configurándola</returns>
        public ColumnConfigurator<TDataItem> AddColumnExpr(Func<TDataItem, object> expr, string title)
        {
            var columnConfigurator = new ColumnConfigurator<TDataItem>();

            columnConfigurator.Expression = expr;
            columnConfigurator._columnHeaderFormat.Text(title);
            columnConfigurator._orderFromMetadata = int.MaxValue;
            _columnCol.Add(columnConfigurator);

            return columnConfigurator;
        }

        /// <summary>
        /// Borra todas las columnas
        /// </summary>
        public void Clear()
        {
            _columnCol.Clear();
        }

        /// <summary>
        /// Oculta una columna
        /// </summary>
        /// <typeparam name="TProp"></typeparam>
        /// <param name="expression">Expresión lambda con la propiedad correspondiente a la columna que no se pintará</param>
        /// <returns></returns>
        public void HideColumn<TProp>(Expression<Func<TDataItem, TProp>> expression)
        {
            PropertyInfo propertyInfo = ExtractPropertyInfoFromExpression(expression);

            _columnCol.RemoveAll(p => p.PropertyInfo != null && p.PropertyInfo.Name == propertyInfo.Name);

            return;
        }

        internal ColumnConfigurator<TDataItem> AddColumn(ColumnConfigurator<TDataItem> column)
        {
            _columnCol.Add(column);
            return column;
        }

        /// <summary>
        /// Comprueba que no haya dos columnas con el mismo título
        /// </summary>
        /// <exception cref="DuplicatedColumnTitleException">Si hay títulos repetidos</exception>
        internal void EnsureUniqueTitles()
        {
            var duplicated = _columnCol
                .Select(p => p._columnHeaderFormat._text)
                .Where(title => !string.IsNullOrEmpty(title))
                .GroupBy(title => title)
                .FirstOrDefault(group => group.Count() > 1);

            if (duplicated != null)
            {
                throw new DuplicatedColumnTitleException(duplicated.Key);
            }
        }

        internal IList<ColumnConfigurator<TDataItem>> GetColumns()
        {
            return _columnCol;
        }

        private PropertyInfo ExtractPropertyInfoFromExpression<TProp>(Expression<Func<TDataItem, TProp>> expression)
        {
            var body = expression.Body as MemberExpression;
            if (body == null)
            {
                throw new ArgumentException("'expression' should be a member expression");
            }
            var propertyInfo = (PropertyInfo)body.Member;
            return propertyInfo;
        }
    }
}