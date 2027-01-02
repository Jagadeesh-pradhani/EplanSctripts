# EPLAN Macro Selector and Creator

This folder contains two independent EPLAN C# script plug-ins:

- `MacroSelector.cs` declares `EplanMacroSelector_Show`. It searches `.ema` window macros and
  `.emp` page macros, shows their metadata, and imports one macro or a configured component
  assembly into the open project.
- `MacroCreator.cs` declares `EplanMacroCreator_Show`. It creates a window or page macro from the
  current EPLAN selection and writes searchable metadata beside the macro.

The existing EPLAN buttons are external to these scripts. Configure each button to run its
corresponding action name; this project does not create ribbon buttons. The selector window is
modeless so EPLAN's graphical editor can receive the cursor-placement interaction while it remains
open.

## Architecture

Both scripts read `macro_selector.cfg` every time their action opens. The config has named macro
locations, default insertion settings, and optional assembly definitions. No script reload is
needed after editing it; close and reopen the selector to apply the new settings.

Every macro may have a sidecar named `<macro-file>.meta.cfg`, for example
`starter.ema.meta.cfg`. Sidecars carry the macro category (`MacroType`), user-defined `Type`,
category, display title, manufacturer, family, keywords, and description used by search. Older
sidecars with only `Type=MCB` continue to work as taxonomy metadata. When no sidecar exists, the
selector still lists the macro using its filename and infers a category from its extension/name.

The location picker searches one named library or all configured libraries. The category tree keeps
MCB and MPCB exact: choosing **MCB** does not show MPCBs, and choosing
**MPCB** does not show MCBs. **Circuit breakers** is the parent category and includes MCB, MPCB,
and other breaker types. Free-text searches cover title, macro category, user-defined type,
category, legacy part-number metadata, manufacturer, family, keywords, and description.

An assembly is a set of `.ema` component slots with explicit X/Y offsets in millimeters. The
included `MotorStarter3Phase` example has slots for power input, MPCB, contactor, terminal block,
and motor. During import, each slot has its own macro picker, so components can be swapped without
editing the assembly script. Page macros (`.emp`) are imported as pages and are not treated as
window-macro components.

Macro creation uses EPLAN's `WindowMacro.Create` and `PageMacro.Create` APIs. Metadata is written
to a plain text sidecar; the description is also supplied to EPLAN when creating the macro.
Reflection is used for EPLAN API types because the built-in script registration compiler does not
reference all DataModel/HEServices assemblies by default. DataModel reads and writes are enclosed
in EPLAN `LockingStep` scopes, as required when these actions run from the script host.

## Install

1. Copy `MacroSelector.cs` and `MacroCreator.cs` to a local folder that EPLAN can read.
2. Copy `macro_selector.cfg` to `%APPDATA%\EplanMacroToolkit\macro_selector.cfg`. Create the
   directory if it does not exist. Set one or more paths in `[Locations]` for the macro libraries
   on that machine.
   Alternatively, set the Windows environment variable `EPLAN_MACRO_TOOLKIT_CFG` to the config
   file's full path.
3. In EPLAN, run `RegisterScriptDlg` once for `MacroSelector.cs` and once for `MacroCreator.cs`.
   Register again after replacing either script file.
4. Configure the existing external buttons to invoke `EplanMacroSelector_Show` and
   `EplanMacroCreator_Show`.

The EPLAN installation itself is required. No NuGet packages, third-party DLLs, or helper
executables are used.

## Use the selector

1. Open the target project and activate the page where a window macro should be placed.
2. Press the existing selector button.
3. Choose a macro location, then browse the category tree or type a name, type, or category into Search. Selecting
   **Circuit breakers** returns all breaker subtypes; selecting MCB or MPCB narrows to that type.
4. Select an `.ema` and representation/variant, then choose **Preview selected** to open EPLAN's
   native macro preview. **Import selected** arms EPLAN's interactive insertion; place the macro on
   the active editor page. EPLAN handles any Tab-based variant cycling supported by that interaction.
   The preview is a separate EPLAN window, not embedded in the selector.
5. For an `.emp`, choose the page after which EPLAN should add the macro pages. The current public
   `Insert.PageMacro` API does not expose a page-macro variant argument, so the selector cannot
   choose or edit variants inside a saved page macro. Although page macros expose placeholders,
   using them to swap nested macro variants has not been verified and is not automated.
6. To build a configured module, choose an assembly. Select a macro independently for each slot;
   the configured offsets are relative to the chosen insertion point. Press **Import selected**.

## Use the creator

1. In EPLAN, select the placements for a window macro, or select the pages for a page macro.
2. Press the existing creator button. Choose the macro category, enter an optional `Type` property,
   and fill in the title, category, manufacturer, family, keywords, and description.
3. Choose a filename and confirm **Create**. The macro and its metadata sidecar are saved under
   the selected named library location.
4. Return to the selector and search by the saved metadata. The updated sidecar is read on each
   selector launch.

## Configuration format

`macro_selector.cfg` is UTF-8 INI-style text. Keys are read on every action invocation:

- `[Locations]` contains one `Name=folder-path` entry per library. The selector can search a single
  location or all of them; the creator lets you choose where to save.
- `[General]` contains the backward-compatible `MacroRoot` fallback, `MetadataSuffix`, `DefaultRepresentation`,
  `DefaultWindowVariant`, `InsertionX`, `InsertionY`, and `PageMacroNumeration`.
- `[Module:<id>]` contains a display `Name`, semicolon-separated `Slots`, and for each slot
  `Slot.<name>.Type`, `Slot.<name>.X`, and `Slot.<name>.Y`.

To add another library, add a named entry to `[Locations]`. If the section is absent or empty,
`MacroRoot` supplies the default location. To add another assembly, add a `[Module:<id>]` section
and its slots. The creator's macro-category taxonomy is separate from the optional user-defined
`Type` metadata field.
