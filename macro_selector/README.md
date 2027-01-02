# EPLAN Macro Selector and Creator

This folder contains two independent EPLAN C# script plug-ins:

- `MacroSelector.cs` declares `EplanMacroSelector_Show`. It searches `.ema` window macros and
  `.emp` page macros, shows their metadata, and imports one macro or a configured component
  assembly into the open project.
- `MacroCreator.cs` declares `EplanMacroCreator_Show`. It creates a window or page macro from the
  current EPLAN selection and writes searchable metadata beside the macro.

The existing EPLAN buttons are external to these scripts. Configure each button to run its
corresponding action name; this project does not create ribbon buttons.

## Architecture

Both scripts read `macro_selector.cfg` every time their action opens. The config has the macro
library root, default insertion settings, and optional assembly definitions. No script reload is
needed after editing it; close and reopen the selector to apply the new settings.

Every macro may have a sidecar named `<macro-file>.meta.cfg`, for example
`starter.ema.meta.cfg`. Sidecars carry the type, category, display title, part number, manufacturer,
family, keywords, and description used by search. When no sidecar exists, the selector still lists
the macro using its filename and infers a type from its extension/name.

The category tree keeps MCB and MPCB exact: choosing **MCB** does not show MPCBs, and choosing
**MPCB** does not show MCBs. **Circuit breakers** is the parent category and includes MCB, MPCB,
and other breaker types. Free-text searches cover title, type, category, part number, manufacturer,
family, keywords, and description.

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
   directory if it does not exist. Set `MacroRoot` to the macro-library folder on that machine.
   Alternatively, set the Windows environment variable `EPLAN_MACRO_TOOLKIT_CFG` to the config
   file's full path.
3. In EPLAN, run `RegisterScriptDlg` once for `MacroSelector.cs` and once for `MacroCreator.cs`.
   Register again after replacing either script file.
4. Configure the existing external buttons to invoke `EplanMacroSelector_Show` and
   `EplanMacroCreator_Show`.

The EPLAN installation itself is required. No NuGet packages, third-party DLLs, or helper
executables are used.

## Use the selector

1. Open the target project and activate the page where the window macro should be placed.
2. Press the existing selector button.
3. Browse the category tree or type a part number, name, or category into Search. Selecting
   **Circuit breakers** returns all breaker subtypes; selecting MCB or MPCB narrows to that type.
4. For a single `.ema`, select the destination page, representation, variant, and insertion point.
   For an `.emp`, choose the page after which EPLAN should add the macro pages.
5. To build a configured module, choose an assembly. Select a macro independently for each slot;
   the configured offsets are relative to the chosen insertion point. Press **Import assembly**.

## Use the creator

1. In EPLAN, select the placements for a window macro, or select the pages for a page macro.
2. Press the existing creator button. Choose the macro type and fill in the title, category,
   part/manufacturer data, family, keywords, and description.
3. Choose a filename and confirm **Create**. The macro and its metadata sidecar are saved under
   `MacroRoot`.
4. Return to the selector and search by the saved metadata. The updated sidecar is read on each
   selector launch.

## Configuration format

`macro_selector.cfg` is UTF-8 INI-style text. Keys are read on every action invocation:

- `[General]` contains `MacroRoot`, `MetadataSuffix`, `DefaultRepresentation`,
  `DefaultWindowVariant`, `InsertionX`, `InsertionY`, and `PageMacroNumeration`.
- `[Module:<id>]` contains a display `Name`, semicolon-separated `Slots`, and for each slot
  `Slot.<name>.Type`, `Slot.<name>.X`, and `Slot.<name>.Y`.

To add another assembly, add a `[Module:<id>]` section and its slots. To add a new macro category,
use a new metadata `Type` and `Category`; the creator also offers a custom type.
