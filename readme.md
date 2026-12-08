# IntNovAction Excel Exporter

[![NuGet](https://img.shields.io/nuget/v/IntNovAction.Utils.ExcelExporter.svg)](https://www.nuget.org/packages/IntNovAction.Utils.ExcelExporter/)
[![NuGet downloads](https://img.shields.io/nuget/dt/IntNovAction.Utils.ExcelExporter.svg)](https://www.nuget.org/packages/IntNovAction.Utils.ExcelExporter/)
[![CI](https://github.com/IntNovAction/IntNovAction.Utils.ExcelExporter/actions/workflows/ci.yml/badge.svg)](https://github.com/IntNovAction/IntNovAction.Utils.ExcelExporter/actions/workflows/ci.yml)
[![.NET Standard 2.0](https://img.shields.io/badge/.NET%20Standard-2.0-512BD4.svg)](https://learn.microsoft.com/dotnet/standard/net-standard)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

Librería .NET para **exportar cualquier `IEnumerable<T>` a Excel (.xlsx)** con una API fluida, sin plantillas ni código repetitivo. Genera las columnas a partir de tu clase, aplica formato condicional por fila, admite varias hojas y devuelve el fichero como `byte[]` listo para guardar en disco o descargar desde una API.

Está construida sobre [ClosedXML](https://github.com/ClosedXML/ClosedXML), así que no necesita tener Microsoft Office instalado. Es un proyecto open source desarrollado y mantenido por [IntNovAction](https://www.intnovaction.com).

## Tabla de contenidos

- [Características](#características)
- [Instalación](#instalación)
- [Inicio rápido](#inicio-rápido)
- [Descargar el Excel desde ASP.NET Core](#descargar-el-excel-desde-aspnet-core)
- [Guía de uso](#guía-de-uso)
  - [Columnas generadas con el atributo `Display`](#columnas-generadas-con-el-atributo-display)
  - [Varias hojas en el mismo libro](#varias-hojas-en-el-mismo-libro)
  - [Elegir y ordenar columnas](#elegir-y-ordenar-columnas)
  - [Ocultar columnas](#ocultar-columnas)
  - [Columnas calculadas](#columnas-calculadas)
  - [Formato y ancho de columna](#formato-y-ancho-de-columna)
  - [Formato condicional de filas](#formato-condicional-de-filas)
  - [Título de la hoja](#título-de-la-hoja)
  - [Estilos por defecto](#estilos-por-defecto)
  - [Posición de la tabla](#posición-de-la-tabla)
  - [Ocultar la cabecera de columnas](#ocultar-la-cabecera-de-columnas)
  - [Celdas personalizadas](#celdas-personalizadas)
  - [Ajustar la impresión a una página](#ajustar-la-impresión-a-una-página)
  - [Rellenar un Excel existente (plantillas)](#rellenar-un-excel-existente-plantillas)
- [Referencia de formatos](#referencia-de-formatos)
- [Ejemplo completo: informe de ventas](#ejemplo-completo-informe-de-ventas)
- [Errores habituales](#errores-habituales)
- [¿Necesitas ayuda?](#necesitas-ayuda)
- [Contribuir](#contribuir)
- [Licencia](#licencia)

## Características

- Exporta listas tipadas (`IEnumerable<T>`) a ficheros `.xlsx` en una sola línea.
- Acepta cualquier origen de datos: listas, arrays, consultas LINQ o de Entity Framework (se enumeran una sola vez) y también `record` sin constructor vacío.
- Genera las columnas automáticamente a partir de las propiedades públicas, respetando `[Display(Name, Order)]`.
- Permite añadir, quitar, renombrar y reordenar columnas, o crear columnas calculadas con expresiones.
- Formato condicional por fila: negrita, cursiva, subrayado, colores, tamaño de fuente, bordes…
- Formato y ancho por columna, y formato de las cabeceras.
- Varias hojas en el mismo libro, cada una con su propio tipo de datos.
- Título de hoja, celdas con contenido libre y posición inicial configurable.
- Puede rellenar un Excel existente para usarlo como plantilla.
- Compatible con .NET Standard 2.0: funciona en .NET Framework 4.6.2+, .NET Core 2.0+ y .NET 5 o posterior (incluido .NET 10).

## Instalación

Con la CLI de .NET:

```bash
dotnet add package IntNovAction.Utils.ExcelExporter
```

Con la consola del Package Manager de Visual Studio:

```powershell
Install-Package IntNovAction.Utils.ExcelExporter
```

O directamente en el `.csproj`:

```xml
<PackageReference Include="IntNovAction.Utils.ExcelExporter" Version="3.0.0" />
```

## Inicio rápido

```c#
using IntNovAction.Utils.ExcelExporter;

public class Cliente
{
    public string Nombre { get; set; }
    public string Email { get; set; }
    public int Pedidos { get; set; }
}

var clientes = new List<Cliente>
{
    new Cliente { Nombre = "Ana",   Email = "ana@example.com",   Pedidos = 12 },
    new Cliente { Nombre = "Lucía", Email = "lucia@example.com", Pedidos = 3 },
};

byte[] excel = new Exporter()
    .AddSheet<Cliente>(sheet => sheet
        .Name("Clientes")
        .SetData(clientes))
    .Export();

File.WriteAllBytes("clientes.xlsx", excel);
```

El resultado es un libro con una hoja llamada *Clientes*, una fila de cabecera (`Nombre`, `Email`, `Pedidos`) y una fila por cada elemento de la lista.

## Descargar el Excel desde ASP.NET Core

Como `Export()` devuelve un `byte[]`, basta con devolverlo con el tipo MIME de Excel:

```c#
[HttpGet("clientes/excel")]
public IActionResult DescargarClientes()
{
    var clientes = _clientesService.ObtenerTodos();

    var excel = new Exporter()
        .AddSheet<Cliente>(s => s.Name("Clientes").SetData(clientes).ApplyDefaultStyles())
        .Export();

    return File(
        excel,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        $"clientes-{DateTime.Today:yyyy-MM-dd}.xlsx");
}
```

En Minimal APIs es igual de sencillo:

```c#
app.MapGet("/clientes/excel", (IClientesService service) =>
{
    var excel = new Exporter()
        .AddSheet<Cliente>(s => s.Name("Clientes").SetData(service.ObtenerTodos()))
        .Export();

    return Results.File(excel,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "clientes.xlsx");
});
```

## Guía de uso

Los ejemplos de esta sección usan esta clase y estos datos:

```c#
public class TestListItem
{
    [Display(Name = "PropA Disp Name", Order = 2)]
    public string PropA { get; set; }

    [Display(Order = 3)]
    public string PropB { get; set; }

    public int PropC { get; set; }
}

var dataToExport = new List<TestListItem>();
for (int i = 0; i < 5; i++)
{
    dataToExport.Add(new TestListItem
    {
        PropA = $"PropA - {i}",
        PropB = $"PropB - {i}",
        PropC = i,
    });
}
```

Todas las opciones de una hoja se encadenan dentro de `AddSheet`, y al final se llama a `Export()`:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.Name("Sheet Name").SetData(dataToExport));

byte[] result = exporter.Export();
```

### Columnas generadas con el atributo `Display`

Si no configuras columnas, la librería crea una por cada propiedad pública de la clase:

- El texto de la cabecera es `Display.Name` o, si no existe, el nombre de la propiedad.
- Las columnas se ordenan por `Display.Order`. Las propiedades sin orden (tengan o no el atributo) van detrás, en el orden en que están declaradas en la clase.

El atributo está en `System.ComponentModel.DataAnnotations`, el mismo que ya usas en tus modelos de ASP.NET, así que puedes exportar directamente tus DTO o ViewModels.

### Varias hojas en el mismo libro

Llama a `AddSheet` tantas veces como hojas necesites. Cada hoja puede tener su propio tipo de datos y aparecen en el orden en que se añaden.

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name"))
    .AddSheet<OtroTipo>(c => c.SetData(otrosDatos).Name("Sheet 2 Name"));
```

Si quieres que el orden de las pestañas no dependa del orden en el código, usa `Order(...)`:

```c#
var exporter = new Exporter()
    .AddSheet<Detalle>(c => c.Name("Detalle").SetData(detalle).Order(2))
    .AddSheet<Resumen>(c => c.Name("Resumen").SetData(resumen).Order(1)); // Resumen será la primera pestaña
```

> Cada hoja debe tener un nombre distinto (Excel no distingue mayúsculas); si se repite se lanza `DuplicatedSheetNameException`. Si no le das nombre, se le asigna uno automáticamente (`Sheet1`, `Sheet2`…).

### Elegir y ordenar columnas

Con `Columns` puedes partir de cero (`Clear()`) y añadir solo las columnas que quieras, en el orden en que las añadas. Sin `Clear()`, `AddColumn` añade la columna al final de las autogeneradas. Se pueden repetir propiedades, pero cada columna debe tener un título distinto; si no, se lanza `DuplicatedColumnTitleException` (salvo que la cabecera esté oculta con `HideColumnHeaders()`):

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Columns(cols =>
        {
            cols.Clear(); // Elimina las columnas autogeneradas
            cols.AddColumn(prop => prop.PropA);
            cols.AddColumn(prop => prop.PropA).Header("Prop A (2)");
        })
    );
```

La cabecera también admite formato:

```c#
cols.AddColumn(prop => prop.PropC)
    .Header(h => h.Text("Importe").Format(f => f.Italic().BackgroundColor(230, 230, 230)));
```

### Ocultar columnas

`HideColumn` quita una columna autogenerada sin tener que redefinir el resto. Es muy útil para no mostrar IDs u otros campos internos de un DTO:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Columns(cols => cols.HideColumn(prop => prop.PropA))
    );
```

### Columnas calculadas

`AddColumnExpr` añade una columna cuyo valor se calcula con una expresión. Como no hay propiedad de la que sacar el nombre, hay que indicar el título:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Columns(cols =>
        {
            cols.Clear();
            cols.AddColumn(prop => prop.PropA);
            cols.AddColumnExpr(prop => prop.PropC + 1, "PropC plus 1");
            cols.AddColumnExpr(prop => prop.PropC > 2 ? "Sí" : "No", "¿Mayor que 2?");
        })
    );
```

### Formato y ancho de columna

`DataFormat` aplica formato a todas las celdas de datos de una columna y permite fijar su ancho. Si el formato de una columna entra en conflicto con una regla de fila, **prevalece el de la fila**.

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Columns(cols =>
        {
            cols.Clear();
            cols.AddColumn(prop => prop.PropA);
            cols.AddColumn(prop => prop.PropB).DataFormat(f => f.Width(50).Bold());
        })
    );
```

> `Width` debe ir al principio de la cadena, porque el resto de métodos de formato devuelven un `FormatConfigurator` genérico. `DataFormat` debe ser la última llamada sobre la columna.

### Formato condicional de filas

`AddFormatRule` recibe una condición sobre cada elemento y el formato a aplicar a la fila entera cuando se cumple. Se pueden añadir tantas reglas como necesites.

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport)
        .Name("Sheet Name")
        // Si PropC vale 3, fila en negrita y cursiva
        .AddFormatRule(p => p.PropC == 3, format => format.Bold().Italic())
        // Filas con PropC mayor que 3, en rojo sobre fondo rosa claro
        .AddFormatRule(p => p.PropC > 3, format => format.Color(156, 0, 6).BackgroundColor(255, 199, 206))
    );
```

### Título de la hoja

`Title()` escribe el nombre de la hoja como título encima de la tabla:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Title()
    );
```

También se puede personalizar el texto y el formato:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name")
        .Title(t => t.Text("Title Text").Format(f => f.Bold().FontSize(16)))
    );
```

> El título se escribe en la posición inicial de la tabla (ver `SetCoordinates`) y la cabecera de columnas pasa a la fila siguiente. Si usas `Title()` sin texto, llama antes a `Name(...)`: el título toma el nombre que tenga la hoja en ese momento.

### Estilos por defecto

Si no quieres dar formato a mano, `ApplyDefaultStyles()` aplica un estilo predefinido al título y a la cabecera de columnas:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport)
        .Name("Sheet Name")
        .Title()
        .ApplyDefaultStyles()
    );
```

### Posición de la tabla

Por defecto la tabla empieza en `A1`. Con `SetCoordinates(fila, columna)` puedes moverla (los índices empiezan en 1):

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport)
        .Name("Sheet Name")
        .SetCoordinates(3, 2) // Empieza en B3
    );
```

### Ocultar la cabecera de columnas

Para escribir solo los datos, sin la fila con los nombres de las columnas:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).Name("Sheet Name").HideColumnHeaders());
```

### Celdas personalizadas

`SetCustomContent(fila, columna, texto)` escribe contenido libre en cualquier celda, fuera de la tabla de datos. Sirve para notas, fechas de generación, totales o etiquetas. Combínalo con `SetCoordinates` para dejar sitio a la tabla:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport)
        .Name("Sheet Name")
        .SetCoordinates(4, 1)
        .SetCustomContent(1, 1, "Título personalizado", f => f.Bold().FontSize(14))
        .SetCustomContent(2, 1, $"Generado el {DateTime.Now:g}", f => f.Italic())
    );
```

### Ajustar la impresión a una página

`PrintInOnePage()` establece el área de impresión (título, cabecera y datos) y ajusta la escala para que, al imprimir, todo quepa en una sola página:

```c#
var exporter = new Exporter()
    .AddSheet<TestListItem>(c => c.SetData(dataToExport)
        .Name("Sheet Name")
        .PrintInOnePage()
    );
```

### Rellenar un Excel existente (plantillas)

Si pasas un `Stream` con un `.xlsx` al constructor, la librería trabaja sobre ese libro en lugar de crear uno nuevo. Cada `AddSheet` escribe en la hoja que ocupa la misma posición (la primera hoja añadida va a la primera hoja del fichero, y así sucesivamente) y conserva el resto del contenido y el formato de la plantilla.

```c#
using var plantilla = File.OpenRead("plantilla-informe.xlsx");

var excel = new Exporter(plantilla)
    .AddSheet<TestListItem>(c => c.SetData(dataToExport).SetCoordinates(5, 1))
    .Export();

File.WriteAllBytes("informe.xlsx", excel);
```

Así puedes diseñar el logotipo, los encabezados y los colores corporativos en Excel y dejar que el código rellene solo los datos.

## Referencia de formatos

Estos métodos están disponibles en las reglas de fila (`AddFormatRule`), en el formato de columna (`DataFormat`), en las cabeceras (`Header(h => h.Format(...))`), en el título y en las celdas personalizadas. Se pueden encadenar.

| Método | Descripción |
| --- | --- |
| `Bold()` | Texto en negrita |
| `Italic()` | Texto en cursiva |
| `Underline()` | Texto subrayado |
| `FontSize(int)` | Tamaño de fuente |
| `Color(r, g, b)` | Color del texto (RGB, 0-255) |
| `BackgroundColor(r, g, b)` | Color de fondo de la celda (RGB, 0-255) |
| `BottomBorder()` | Borde inferior |
| `Width(double)` | Ancho de la columna (solo en `DataFormat`) |

## Ejemplo completo: informe de ventas

Un ejemplo realista con dos hojas, columnas a medida, formato condicional y celdas de resumen:

```c#
public class Venta
{
    public int Id { get; set; }

    [Display(Name = "Fecha", Order = 1)]
    public DateTime Fecha { get; set; }

    [Display(Name = "Cliente", Order = 2)]
    public string Cliente { get; set; }

    [Display(Name = "Importe (€)", Order = 3)]
    public decimal Importe { get; set; }

    [Display(Name = "Estado", Order = 4)]
    public string Estado { get; set; }
}

public class ResumenCliente
{
    [Display(Name = "Cliente", Order = 1)]
    public string Cliente { get; set; }

    [Display(Name = "Nº ventas", Order = 2)]
    public int NumeroVentas { get; set; }

    [Display(Name = "Total (€)", Order = 3)]
    public decimal Total { get; set; }
}

var resumen = ventas
    .GroupBy(v => v.Cliente)
    .Select(g => new ResumenCliente
    {
        Cliente = g.Key,
        NumeroVentas = g.Count(),
        Total = g.Sum(v => v.Importe),
    })
    .OrderByDescending(r => r.Total)
    .ToList();

byte[] excel = new Exporter()
    .AddSheet<Venta>(s => s
        .Name("Ventas")
        .ApplyDefaultStyles()
        .SetCustomContent(1, 1, "Ventas del mes", f => f.Bold().FontSize(16))
        .SetCustomContent(2, 1, $"Generado el {DateTime.Now:g}", f => f.Italic().Color(120, 120, 120))
        .SetCoordinates(4, 1)
        .SetData(ventas)
        .Columns(cols =>
        {
            cols.Clear(); // Definimos las columnas a mano (el Id no se exporta)
            cols.AddColumn(v => v.Fecha);
            cols.AddColumn(v => v.Cliente).DataFormat(f => f.Width(35));
            cols.AddColumn(v => v.Importe);
            cols.AddColumnExpr(v => v.Importe * 1.21m, "Importe con IVA (€)");
            cols.AddColumn(v => v.Estado);
        })
        .AddFormatRule(v => v.Estado == "Anulada", f => f.Italic().Color(150, 150, 150))
        .AddFormatRule(v => v.Importe >= 10000, f => f.Bold().BackgroundColor(226, 239, 218))
        .PrintInOnePage())
    .AddSheet<ResumenCliente>(s => s
        .Name("Resumen")
        .Title()
        .ApplyDefaultStyles()
        .SetData(resumen))
    .Export();

File.WriteAllBytes($"ventas-{DateTime.Today:yyyy-MM}.xlsx", excel);
```

## Errores habituales

- **`DuplicatedSheetNameException`**: dos hojas tienen el mismo nombre, aunque cambien mayúsculas y minúsculas. Dale a cada hoja un `Name(...)` distinto.
- **`DuplicatedColumnTitleException`**: dos columnas de la misma hoja tienen el mismo título (por ejemplo, añades una propiedad que ya estaba entre las autogeneradas sin llamar a `Clear()`). Usa `Clear()`, `HideColumn(...)` o cambia el título con `Header("...")`.
- **`ArgumentOutOfRangeException`** en `SetCoordinates` o `SetCustomContent`: las filas y columnas empiezan en 1, no en 0.
- **El título sale vacío**: llama a `Name(...)` antes de `Title()`, o indica el texto con `Title(t => t.Text("..."))`.
- **No compila `f.Bold().Width(50)`**: pon `Width` primero: `f.Width(50).Bold()`.

## ¿Necesitas ayuda?

¿Necesitas integrar exportaciones a Excel u otros desarrollos .NET en tu aplicación? En [IntNovAction](https://www.intnovaction.com) podemos ayudarte.

## Contribuir

Las *issues* y *pull requests* son bienvenidas. Para trabajar en local:

```bash
git clone https://github.com/intnovaction/IntNovAction.Utils.ExcelExporter.git
cd IntNovAction.Utils.ExcelExporter
dotnet test
```

## Licencia

Distribuido bajo licencia [MIT](https://github.com/intnovaction/IntNovAction.Utils.ExcelExporter/blob/master/LICENSE.txt).

---

Si esta librería te resulta útil, deja una ⭐ en el repositorio.
