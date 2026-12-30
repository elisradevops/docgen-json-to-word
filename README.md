# docgen-json-to-word

ASP.NET Core (.NET 6) service that renders DocGen's JSON into Word and Excel files with OpenXML. It is the last step of document generation: it receives finished content and a template, and produces the file. It does not read Azure DevOps.

## How a Word request is handled

1. `POST /api/word/create` receives the model: upload settings, template location, content controls (inline, or as JSON files listed in `JsonDataList` and downloaded from S3/MinIO), attachments and formatting settings.
2. The template is downloaded. Without a usable `TemplatePath`, the service builds a temporary template with a content control per `ContentControls[*].Title`.
3. Attachments are downloaded from S3/MinIO.
4. `WordService` fills the content controls.
5. The file is uploaded to S3/MinIO, or returned directly when `UploadProperties.EnableDirectDownload` is true.
6. Temporary files are removed.

## API

| Method | Route | Purpose |
|---|---|---|
| POST | `/api/word/create` | render a Word document |
| POST | `/api/word/create-by-file` | render from a model file |
| POST | `/api/excel/create` | render an Excel report |
| POST | `/api/excel/create-zip` | render several workbooks as a zip |
| GET | `/api/word/status`, `/api/excel/status`, `/health` | status |

Swagger UI is served at `/`. The container listens on port 5000.

S3/MinIO endpoint and keys arrive **in each request** (`UploadProperties`), not in this service's configuration.

Optional environment variables: `DIAGNOSTICS_INGEST_URL`, `DIAGNOSTICS_INGEST_TOKEN` (forward log records to the DocGen diagnostics endpoint).

## Layout

| Path | Contents |
|---|---|
| `src/Controllers/` | Word, Excel and health endpoints |
| `src/Services/` | one service per document concern (paragraph, table, picture, text, HTML, content control, validation) and the report services |
| `src/Services/ExcelServices/` | spreadsheet building |
| `src/Models/` | request and document models |
| `src/Converters/` | JSON to model conversion |
| `lib/` | `HtmlToOpenXml.Custom.dll`, a patched library referenced directly (not from NuGet) |
| `JsonToWord.Tests/` | tests |

Services are registered in `src/Startup.cs`.

## Develop

Needs the .NET 6 SDK; Docker is not required.

```bash
dotnet restore JsonToWord.sln
dotnet build JsonToWord.sln
dotnet test JsonToWord.sln
dotnet run --project src/JsonToWord.csproj
```

The image build (`dockerfile`) also runs the tests, so a failing test fails the image. Build argument: `APP_VERSION`.

## Release

The version is `<Version>` in `src/JsonToWord.csproj`.

Today (GitHub Actions, on merge to `main`): `release.yml` bumps the version from the last commit message (`BREAKING CHANGE`/`major`/`!:` major; `feat`/`feature`/`minor` minor; otherwise patch), commits it with `[skip ci]`, tags `vX.Y.Z`, and pushes `elisradevops/docgen-json-to-word` to Docker Hub.

After the move to Azure DevOps Server the pipeline must keep those version rules and push the image to the JFrog Docker repository under the same `elisradevops/docgen-json-to-word` path, with an exact version tag. NuGet packages and base images must also come through JFrog.

## Rules

- Keep document layout logic here and data logic upstream. If the input is wrong, fix the producer (content-control, skins or data-provider) instead of patching it here.
- Changes to expected fields, ordering or table structure affect other repositories.
- A change in the look of a document is a behaviour change: add a regression test and open a sample output.
- Dispose documents and streams; don't swallow rendering errors.
