using ClosedXML.Excel;
using AwesomeAssertions;
using IntNovAction.Utils.ExcelExporter.Exceptions;
using IntNovAction.Utils.ExcelExporter.Tests.TestObjects;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.IO;
using System.Linq;

namespace IntNovAction.Utils.ExcelExporter.Tests.IntegrationTests
{
    [TestClass]
    public class ImprovementsTests
    {
        public record ItemWithoutDefaultConstructor(string Name, int Value);

        public class ItemWithSpecialProperties
        {
            public static string StaticProp { get; set; } = "static";

            public string Name { get; set; }

            public string WriteOnly { set { } }

            public string this[int index] => index.ToString();
        }

        public class ItemWithMixedOrder
        {
            public string NoDisplay1 { get; set; }

            [Display(Name = "Display without order")]
            public string DisplayWithoutOrder { get; set; }

            [Display(Order = 1)]
            public string Ordered { get; set; }

            public string NoDisplay2 { get; set; }
        }

        private static XLWorkbook Open(byte[] excel) => new XLWorkbook(new MemoryStream(excel));

        [TestMethod]
        [TestCategory(Categories.ColumnsConfig)]
        public void Columns_without_order_should_keep_declaration_order_after_ordered_ones()
        {
            var result = new Exporter()
                .AddSheet<ItemWithMixedOrder>(c => c.Name("Sheet").SetData(new[] { new ItemWithMixedOrder() }))
                .Export();

            using (var workbook = Open(result))
            {
                workbook.Worksheet(1).Row(1).CellsUsed().Select(c => c.GetString())
                    .Should().Equal("Ordered", "NoDisplay1", "Display without order", "NoDisplay2");
            }
        }

        [TestMethod]
        [TestCategory(Categories.ColumnsConfig)]
        public void If_two_columns_have_the_same_title_It_should_throw()
        {
            Action act = () => new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Sheet")
                    .Columns(cols =>
                    {
                        cols.Clear();
                        cols.AddColumn(p => p.PropA);
                        cols.AddColumnExpr(p => p.PropC, TestListItem.PropATitle);
                    }));

            act.Should().Throw<DuplicatedColumnTitleException>()
                .Which.DuplicatedTitle.Should().Be(TestListItem.PropATitle);
        }

        [TestMethod]
        [TestCategory(Categories.ColumnsConfig)]
        public void If_column_headers_are_hidden_Duplicated_titles_should_be_allowed()
        {
            Action act = () => new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Sheet").HideColumnHeaders()
                    .Columns(cols =>
                    {
                        cols.AddColumn(p => p.PropA);
                    }))
                .Export();

            act.Should().NotThrow();
        }

        [TestMethod]
        [TestCategory(Categories.Integration)]
        public void If_data_is_a_lazy_enumerable_It_should_be_enumerated_only_once()
        {
            var enumerations = 0;
            IEnumerable<TestListItem> LazyData()
            {
                enumerations++;
                foreach (var item in IntegrationTestsUtils.GenerateItems(5))
                {
                    yield return item;
                }
            }

            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Sheet").SetData(LazyData()))
                .Export();

            enumerations.Should().Be(1);
            using (var workbook = Open(result))
            {
                workbook.Worksheet(1).LastRowUsed().RowNumber().Should().Be(6, "cabecera + 5 filas");
            }
        }

        [TestMethod]
        [TestCategory(Categories.Integration)]
        public void If_data_is_not_set_It_should_write_only_the_headers()
        {
            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Sheet"))
                .Export();

            using (var workbook = Open(result))
            {
                workbook.Worksheet(1).LastRowUsed().RowNumber().Should().Be(1);
            }
        }

        [TestMethod]
        [TestCategory(Categories.Integration)]
        public void If_I_set_the_sheet_order_It_should_be_honored()
        {
            var items = IntegrationTestsUtils.GenerateItems(2);

            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Second").SetData(items).Order(2))
                .AddSheet<TestListItem>(c => c.Name("First").SetData(items).Order(1))
                .Export();

            using (var workbook = Open(result))
            {
                workbook.Worksheets.Select(w => w.Name).Should().Equal("First", "Second");
            }
        }

        [TestMethod]
        [TestCategory(Categories.Integration)]
        public void If_sheets_have_no_name_It_should_generate_one()
        {
            var items = IntegrationTestsUtils.GenerateItems(2);

            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.SetData(items))
                .AddSheet<TestListItem>(c => c.SetData(items))
                .Export();

            using (var workbook = Open(result))
            {
                workbook.Worksheets.Select(w => w.Name).Should().Equal("Sheet1", "Sheet2");
            }
        }

        [TestMethod]
        [TestCategory(Categories.SheetCollection)]
        public void If_sheet_names_differ_only_in_case_It_should_throw()
        {
            Action act = () => new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Datos"))
                .AddSheet<TestListItem>(c => c.Name("DATOS"));

            act.Should().Throw<DuplicatedSheetNameException>();
        }

        [TestMethod]
        [TestCategory(Categories.Title)]
        public void If_I_set_the_name_after_the_title_It_should_use_it_as_title()
        {
            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.Title().Name("Sheet name").SetData(IntegrationTestsUtils.GenerateItems(1)))
                .Export();

            using (var workbook = Open(result))
            {
                workbook.Worksheet(1).Cell(1, 1).GetString().Should().Be("Sheet name");
            }
        }

        [TestMethod]
        [TestCategory(Categories.PrintArea)]
        public void If_I_set_PrintInOnePage_It_should_fit_to_one_page()
        {
            var result = new Exporter()
                .AddSheet<TestListItem>(c => c.Name("Sheet").SetData(IntegrationTestsUtils.GenerateItems(3)).PrintInOnePage())
                .Export();

            using (var workbook = Open(result))
            {
                var pageSetup = workbook.Worksheet(1).PageSetup;
                pageSetup.PagesWide.Should().Be(1);
                pageSetup.PagesTall.Should().Be(1);

                var printArea = pageSetup.PrintAreas.First().RangeAddress;
                printArea.FirstAddress.RowNumber.Should().Be(1);
                printArea.FirstAddress.ColumnNumber.Should().Be(1);
                printArea.LastAddress.RowNumber.Should().Be(4, "cabecera + 3 filas");
                printArea.LastAddress.ColumnNumber.Should().Be(3);
            }
        }

        [TestMethod]
        [TestCategory(Categories.ColumnsConfig)]
        public void If_the_type_has_no_default_constructor_It_should_be_exported()
        {
            var items = new[] { new ItemWithoutDefaultConstructor("A", 1), new ItemWithoutDefaultConstructor("B", 2) };

            var result = new Exporter()
                .AddSheet<ItemWithoutDefaultConstructor>(c => c.Name("Records").SetData(items))
                .Export();

            using (var workbook = Open(result))
            {
                var sheet = workbook.Worksheet(1);
                sheet.Cell(1, 1).GetString().Should().Be("Name");
                sheet.Cell(3, 2).GetValue<int>().Should().Be(2);
            }
        }

        [TestMethod]
        [TestCategory(Categories.ColumnsConfig)]
        public void It_should_ignore_static_write_only_and_indexer_properties()
        {
            var items = new[] { new ItemWithSpecialProperties { Name = "A" } };

            var result = new Exporter()
                .AddSheet<ItemWithSpecialProperties>(c => c.Name("Sheet").SetData(items))
                .Export();

            using (var workbook = Open(result))
            {
                var sheet = workbook.Worksheet(1);
                sheet.Row(1).CellsUsed().Select(c => c.GetString()).Should().Equal("Name");
            }
        }
    }
}
