# SharePoint Search Explorer
This application is a reimplementation of the [SharePoint Search Query Tool (SSQT)](https://github.com/pnp/PnP-Tools/tree/master/Solutions/SharePoint.Search.QueryTool) in C# using the WinUI 3. <BR>

> [!IMPORTANT]
> **Disclaimer:** This application was built with AI-generated code. If you prefer not to use AI-generated software, please do not proceed. 

## About
In my day-to-day work with SharePoint, I very frequently use the venerable [SharePoint Search Query Tool (SSQT)](https://github.com/pnp/PnP-Tools/tree/master/Solutions/SharePoint.Search.QueryTool). However, I recently started to have issues that caused friction when using the application. Namely, I had to sign-in each time I needed to run a query, and the properties windows would often quit unexpexctedly. I've been dabling with vibecoding certain utilities for my document management needs, so I figured I would try supervising a rebuild of a new version of the SSQT. SharePoint Search Explorer is the result of that effort. 

### Project Goals
- Focus the user experience around result properties. While I'm sure that there are a lot of users who focus on diving into payload code and writing their own custom advanced queries, this is not my focus for using the app. Therefore I have prioritized quickly searching for items and displaying their crawled and managed properties. As such, I have hidden the majority of the Power User/Advanced type features by default. 
- Modernize the UI to use the WinUI 3 framework. This would be done to bring the application into cadence with current Windows 11 look and feel. This also offers additional customization and themeing which is always nice to have. 
- Create user experience improvements such as easy filtering of search results, searching for properties, and build-in often used links like navigating to the result parent location, etc. 
- Allow users to create multiple tenant profiles. 
- Keeping sign-in persistent between sessions.
- Application should be portable without any installation required. 
<BR><BR>
![Screenshot](/docs/screenshots/profiles-dark.png)
## Updates
**Settings › About › Check for updates** (and, unless turned off, every start) asks GitHub for the latest release of
[dontthroworanges/SharePointSearchExplorer](https://github.com/dontthroworanges/SharePointSearchExplorer). If its
tag (e.g. `v1.2.0`) is newer than the app's `<Version>`, the release's `.zip` is downloaded in the background to
`%LOCALAPPDATA%\SharePointSearchExplorer\Updates`, checked against GitHub's SHA-256 digest, extracted, and offered
for install. Installing closes the app and hands over to the launcher from the new release, which replaces the `app`
folder (keeping the old one as `app.old` until the new one is in place), updates the launcher, and starts the new
version. If the app's folder needs admin rights, Windows asks for them. Only a copy running from a release folder
(the launcher with `app\` beside it) can update itself; a build from `bin\` can't.

## Continuous integration and releases
[![Build](https://github.com/dontthroworanges/SharePointSearchExplorer/actions/workflows/build.yml/badge.svg)](https://github.com/dontthroworanges/SharePointSearchExplorer/actions/workflows/build.yml)

GitHub Actions ([`.github/workflows/build.yml`](.github/workflows/build.yml)) builds the release `.zip` on every
push to `main` and every pull request. Each run's `.zip` can be downloaded from the run's **Artifacts** section on the
Actions tab for 14 days.

To publish a release:

1. Bump `<Version>` in the csproj (e.g. `1.2.0`) and commit it to `main`.
2. Tag that commit `v<Version>` and push the tag:
   ```
   git tag v1.2.0
   git push origin v1.2.0
   ```

The workflow builds the `.zip`, checks the tag matches `<Version>` (it stops if not), and creates a GitHub release with
`SharePointSearchExplorer-win-x64.zip` attached and notes generated from the commits. Installed copies pick it up on
their next update check. A tag with a suffix, such as `v1.2.0-beta.1`, makes a pre-release, which the update check
ignores.

To build the same release locally (also the VS Code `publish` task):

```
./build/publish.ps1 -Zip
```

This produces the release folder and its `.zip` (`-Runtime win-x86` or `win-arm64` for other architectures):

```
publish/
  SharePointSearchExplorer-win-x64.zip     what a release carries
  win-x64/SharePointSearchExplorer/
    SharePointSearchExplorer.exe           the launcher: run this
    app/                                   the app and all its runtime files
      SharePointSearchExplorer.exe
```

If you attach a `.zip` to a release by hand, keep its name: the updater picks the asset ending in its architecture
(`-win-x64.zip`, `-win-arm64.zip`, …).

## Project layout
| Folder | What it is |
| --- | --- |
| `SharePointSearchExplorer/` | The WinUI 3 app. |
| `SharePointSearchExplorer.Launcher/` | The small `.exe` at the top of the release folder. It starts `app\SharePointSearchExplorer.exe` and installs updates. It targets .NET Framework 4.7.2, which Windows includes, so it needs no runtime of its own. |
| `build/` | `publish.ps1`, which builds the release folder and `.zip`. |

## Install options
The app is a portable folder that runs from anywhere, with nothing to install: extract the `.zip` and run
`SharePointSearchExplorer.exe` at its top. Keep the `app` folder next to it. To add the app to the Start menu,
turn on **Settings › About › Show in the Start menu**. This creates a shortcut for your account only, without admin
rights. The app keeps the shortcut pointing at itself after it updates or moves. Don't rename
`app\SharePointSearchExplorer.exe`: a WinUI app finds its resources by its own file name.
