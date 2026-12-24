# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

SharePoint Search Explorer is an unpackaged WinUI 3 (.NET 8, C#) reimplementation of the PnP SharePoint Search Query Tool. The UX priority is quickly finding items and showing their managed and crawled properties; power-user features (the Advanced Query Rules and Server Response pages) are hidden by default behind `AppSettings.ShowAdvancedPages`.

## Commands

```powershell
# Build (defaults to x64 when no platform is given)
dotnet build SharePointSearchExplorer/SharePointSearchExplorer.csproj

# Run offline against a fake Contoso tenant: no sign-in, throwaway settings in %TEMP%
dotnet run --project SharePointSearchExplorer/SharePointSearchExplorer.csproj -- --demo --demo-theme=Dark

# Build the release folder and .zip (-Runtime win-x64 | win-x86 | win-arm64)
./build/publish.ps1 -Zip
```

There is no test project and no separate lint step. CI (`.github/workflows/build.yml`) only runs `publish.ps1`. The build emits a couple of hundred warnings, including MVVMTK0045 (AOT compatibility) for `[ObservableProperty]` fields; these are existing and not errors.

Without `--demo` (or `SPSE_DEMO=1`), the app uses the real user's profiles, token cache and settings in `%LOCALAPPDATA%\SharePointSearchExplorer`.

## Releases

Bump `<Version>` in `SharePointSearchExplorer/SharePointSearchExplorer.csproj`, commit to `main`, then push the tag `v<Version>`. CI fails if the tag and version differ, because the in-app updater compares them. Publishing the GitHub release is what ships the update to users; suffixed tags (`v1.2.0-beta.1`) become pre-releases, which the updater ignores.

A release is a folder, not a single-file exe:

```
SharePointSearchExplorer.exe        launcher (SharePointSearchExplorer.Launcher, net472 so it needs no runtime)
app\SharePointSearchExplorer.exe    the actual app, self-contained
```

- `UpdateService` (app) and `Program.cs` (launcher) are two halves of one protocol. The app downloads and extracts the new release, runs *its* launcher with `--apply-update --target … --wait <pid>`, and exits; the launcher swaps `app\` (via `app.old`) and restarts the app. Folder and exe names are duplicated in both and must match.
- The updater picks the release asset by its ending (`-win-x64.zip`), so don't rename the zip.
- Never rename the app's exe after building: an unpackaged WinUI app finds its `.pri` resources by exe name. Change `AssemblyName` instead.
- Only a copy running from a release folder can update itself, so update installs can't be exercised from `bin\`.

## Architecture

**Composition.** There is no DI container. `App.OnLaunched` creates the singletons (`App.Settings`, `App.Auth`, `App.SearchService`, `App.Search`, `App.MainWindow`) and everything reaches them statically. `App.Search` is the one `SearchViewModel`, shared by the title-bar query box in `MainWindow` and the pages. Other pages mostly keep their logic in code-behind.

**Search flow.** `MainWindow` query box → `SearchViewModel.SearchAsync` → `SearchService.QueryAsync` (GET `/_api/search/query`, `odata=nometadata`). Property lookups, whose select lists can be too long for a URL, use `PostQueryAsync` (`/_api/search/postquery`, `odata=verbose`), so response parsing handles both JSON shapes. `_currentQuery` in the view model is the query behind the results on screen and is reused for paging and property lookups.

- **Properties of an item** take two requests: query the item, pinned by `WorkId`, with the `ManagedProperties` refiner to get property names, then query it again selecting all of them. Crawled properties come from the `CrawledProperties` refiner and are names only.
- **Advanced queries**: `AdvancedRequest` converts both ways between the page's fields and an editable URL. The URL is sent as is, but must be on the profile's host because the profile's token goes with it. Results land in the same Primary Results list with `_advancedResults` set, so sort and filter changes don't rerun the query, and there is no "load more".
- **History** (`AppSettings.History`) holds both plain query texts and saved advanced requests (entries starting `_api/search/`). Use `AdvancedRequest.IsSaved` to tell them apart anywhere history is read.
- **Server Response page**: shows `SearchViewModel.LastExchange`, the last search's `HttpExchange`. Failed requests carry theirs on `SearchException.Http`. Tokens and form digests are redacted when it is created; keep it that way, since users copy and share these.

**Auth** is per `ConnectionProfile`. `AuthMode.Windows` uses default credentials (on-premises, and POSTs need a form digest). `AuthMode.Browser` uses MSAL: with no client ID in the profile, it uses the built-in SharePoint Online Management Shell client, whose redirect URI only an embedded browser can intercept (hence `WebViewSignIn`); a custom client ID signs in through the system browser.

**Settings.** `SettingsStore` persists `AppSettings` to `settings.json`. Pages bind directly to the `Data` instance, so never replace it; mutate it in place (see `ResetToDefaults`). Display preferences that must update live in templates also go through `Helpers/DisplayOptions.Current`, which `App.OnLaunched` seeds from the settings.

**Demo mode** (`Services/DemoMode.cs`) replaces the `HttpClient` handler, so the real request and response code still runs. New endpoints or refiners need a matching answer there to work under `--demo`.

## Gotchas

- `App` marks all unhandled exceptions as handled and only writes them to debug output, so a bug can look like nothing happened. Check the debugger output.
- WinUI allows one `ContentDialog` at a time; `MainWindow` tracks this with `_dialogOpen`.
- Theme and accent changes must be pushed to every open window: `MainWindow.ApplyTheme` and `ApplyAccentColor` also call into `PropertiesWindow` and `CodeWindow`.
- Icons are Fluent UI System Icons glyphs, used in XAML as `{h:FluentIcon Icon=Search}`. A name must exist in `Helpers/FluentIcons.g.cs` or it throws at runtime. That file is marked auto-generated, but the generator isn't in the repo.
- The Windows App SDK is on the experimental channel because the property tables need `TableView`. The csproj references individual component packages at the versions pinned by the metapackage named in its comment; update them together, and don't switch to the metapackage (it ships large unused AI/ML runtimes).
