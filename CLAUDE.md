# CLAUDE.md

Instrucciones para trabajar en este repositorio (`IntNovAction.Utils.ExcelExporter`): una librería .NET que exporta cualquier `IEnumerable<T>` a Excel (.xlsx) con una API fluida, sobre ClosedXML.

## Estructura

| Ruta | Qué es |
|---|---|
| `IntNovAction.Utils.ExcelExporter.Std/` | La librería. `netstandard2.0`. Es el único proyecto que se empaqueta. |
| `IntNovAction.Utils.ExcelExporterTests.Std/` | Tests. `net10.0`, MSTest + **AwesomeAssertions**. |
| `readme.md` | README del repo **y** del paquete de NuGet (se incluye en el `.nupkg`). |
| `.github/workflows/ci.yml` | CI: restore, build y test en Release en cada push y PR a `master`. |
| `.github/workflows/release.yml` | Publicación en NuGet al empujar un tag `vX.Y.Z`. |
| `.github/dependabot.yml` | Actualizaciones semanales de paquetes NuGet y de GitHub Actions. |

Dentro de la librería: `Exporter.cs` (punto de entrada), `Configurators/` (API fluida de hojas, columnas, títulos y formato), `ExcelWriters/` (escritura con ClosedXML), `Utils/` y `Exceptions/`.

## Comandos

```bash
dotnet build --configuration Release
dotnet test --configuration Release
```

Ejecuta siempre `dotnet test --configuration Release` antes de hacer commit: es lo mismo que comprueba el CI.

## Convenciones

- **Idioma:** español en el README, los comentarios XML, las notas de versión y los mensajes de commit.
- **Documentación XML:** la librería genera el fichero de documentación (`GenerateDocumentationFile`) para IntelliSense. Documenta los miembros públicos nuevos. `CS1591` está silenciado, pero los demás avisos de XML (`CS1572`, `CS1573`, `CS1711`) indican comentarios desfasados respecto a la firma.
- **Tests:** usa AwesomeAssertions (`using AwesomeAssertions;`, API `x.Should().Be(...)`). **No vuelvas a introducir FluentAssertions:** desde la versión 8 tiene licencia comercial. AwesomeAssertions es su fork con licencia Apache 2.0 y la misma API.
- **README:** los ejemplos de código deben compilar con la versión actual de la librería. Si cambias la API pública, revisa el README, porque se publica dentro del paquete.
- **Finales de línea:** `.gitattributes` tiene `* text=auto`, así que el repositorio guarda LF. No conviertas ficheros enteros a CRLF: genera diffs que tocan todas las líneas.

## Dependencias y Dependabot

- Dependabot abre PR semanales. Cada PR se valida solo, sin los demás, así que dos PR pueden fallar o entrar en conflicto aunque juntos funcionen.
- Si un PR falla con `NU1605` (*Detected package downgrade*), suele ser porque una dependencia nueva exige una versión mínima de otra que fijamos más baja (p. ej. `DocumentFormat.OpenXml` 3.5.1 exige `System.IO.Packaging >= 10.0.2`). Se resuelve subiendo también la otra referencia.
- Para integrar varios PR a la vez: fusiónalos en local, resuelve los conflictos del `.csproj` quedándote con las versiones más altas, pasa los tests y sube el resultado a `master`. GitHub marca los PR como fusionados al ver sus commits en `master`.
- Actualizar dependencias **no** publica una versión nueva: para eso hay que seguir los pasos de abajo.

## Versionado

SemVer, en `IntNovAction.Utils.ExcelExporter.Std/IntNovAction.Utils.ExcelExporter.csproj`:

- **Major:** cualquier cambio que altere el comportamiento para quien ya usa el paquete (excepciones nuevas, orden de columnas distinto, dependencias eliminadas…).
- **Minor:** funcionalidad nueva compatible.
- **Patch:** correcciones y actualizaciones de dependencias sin cambio de comportamiento.

## Publicar una versión en NuGet

El paquete **IntNovAction.Utils.ExcelExporter** se publica en nuget.org **solo** desde GitHub Actions, con `.github/workflows/release.yml`, al empujar un tag `vX.Y.Z`. La autenticación usa **Trusted Publishing (OIDC)**: no hay API keys ni secrets.

### Pasos

1. **Subir la versión** en el `.csproj` de la librería:
   - `<Version>`
   - `<AssemblyVersion>` y `<FileVersion>` (formato `X.Y.Z.0`)
   - `<PackageReleaseNotes>`: resumen de los cambios de esta versión, empezando por los que pueden afectar a quien ya usa el paquete.

   El workflow compara el tag con `<Version>` y falla si no coinciden.
2. **Comprobar en local** que compila y pasan los tests:
   ```bash
   dotnet test --configuration Release
   ```
3. **Commit y push a `master`**, y esperar a que el workflow `CI` termine en verde.
4. **Crear y empujar el tag** con la misma versión:
   ```bash
   git tag vX.Y.Z
   git push origin vX.Y.Z
   ```
5. El workflow `Release`:
   1. comprueba que el tag coincide con la versión del `.csproj`;
   2. compila, pasa los tests y empaqueta (`.nupkg` y `.snupkg`);
   3. obtiene una API key temporal con `NuGet/login@v1` (OIDC);
   4. publica en nuget.org con `--skip-duplicate`;
   5. crea la GitHub Release con los paquetes y notas generadas automáticamente.
6. **Verificar** que la versión aparece en https://www.nuget.org/packages/IntNovAction.Utils.ExcelExporter (la indexación puede tardar unos minutos).

### Trusted Publishing (nuget.org)

- La política está en nuget.org > Trusted Publishing, cuenta **IntNovAction**: repo `intnovaction/IntNovAction.Utils.ExcelExporter`, workflow `release.yml`, sin environment.
- Solo permite publicar **nuevas versiones** del paquete `IntNovAction.Utils.ExcelExporter`. No puede crear paquetes nuevos ni publicar otros.
- **No renombrar ni mover `release.yml`** sin actualizar antes la política: está ligada a ese nombre de archivo.
- Si el paso `NuGet login (OIDC)` falla, revisar que la política siga activa y que el workflow conserve `permissions: id-token: write`.

### Reglas

- **No publicar a mano** desde local con una API key.
- **No crear un tag de una versión ya publicada**: NuGet la ignora por `--skip-duplicate`, pero se crearía una GitHub Release duplicada.
- **No cambiar el `PackageId`**: rompería a quien ya usa el paquete.
- **`PackageProjectUrl` apunta a GitHub**, no a la web de IntNovAction. El enlace a la web va en el README.
