# CLAUDE.md

Instrucciones para trabajar en este repositorio (`IntNovAction.Utils.ExcelExporter`).

## Publicar una versión en NuGet

El paquete **IntNovAction.Utils.ExcelExporter** se publica en nuget.org **solo** desde GitHub Actions, con el workflow `.github/workflows/release.yml`, al empujar un tag `vX.Y.Z`. La autenticación usa **Trusted Publishing (OIDC)**: no hay API keys ni secrets.

### Pasos

1. **Subir la versión** en `IntNovAction.Utils.ExcelExporter.Std/IntNovAction.Utils.ExcelExporter.csproj`, siguiendo SemVer:
   - `<Version>`
   - `<AssemblyVersion>`
   - `<FileVersion>`
   - `<PackageReleaseNotes>`: resumen de los cambios de esta versión.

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
