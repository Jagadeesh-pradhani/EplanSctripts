using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;

public sealed class EplanMacroCreatorAction
{
    [DeclareAction("EplanMacroCreator_Show")]
    public void Execute()
    {
        try
        {
            using (var form = new MacroCreatorForm())
                form.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.GetBaseException().Message, "EPLAN Macro Creator",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}

internal sealed class CreatorSettings
{
    public string ConfigPath;
    public string MacroRoot;
    public string MetadataSuffix;
    public List<CreatorMacroLocation> Locations;

    public static CreatorSettings Load()
    {
        var envPath = Environment.GetEnvironmentVariable("EPLAN_MACRO_TOOLKIT_CFG");
        var configPath = String.IsNullOrWhiteSpace(envPath)
            ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "EplanMacroToolkit", "macro_selector.cfg")
            : envPath;
        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var locationValues = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var section = "General";
        if (File.Exists(configPath))
        {
            foreach (var raw in File.ReadAllLines(configPath, Encoding.UTF8))
            {
                var line = raw.Trim();
                if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#"))
                    continue;
                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    section = line.Substring(1, line.Length - 2).Trim();
                    continue;
                }
                var equals = line.IndexOf('=');
                if (equals > 0)
                {
                    var key = line.Substring(0, equals).Trim();
                    var entryValue = line.Substring(equals + 1).Trim();
                    if (String.Equals(section, "Locations", StringComparison.OrdinalIgnoreCase))
                        locationValues[key] = entryValue;
                    else if (String.Equals(section, "General", StringComparison.OrdinalIgnoreCase))
                        values[key] = entryValue;
                }
            }
        }
        string value;
        var settings = new CreatorSettings();
        settings.ConfigPath = configPath;
        settings.MacroRoot = values.TryGetValue("MacroRoot", out value) ? value : @"E:\eplan_files\macros";
        settings.MetadataSuffix = values.TryGetValue("MetadataSuffix", out value) ? value : ".meta.cfg";
        settings.Locations = locationValues.OrderBy(x => x.Key, StringComparer.OrdinalIgnoreCase)
            .Select(x => new CreatorMacroLocation { Name = x.Key, Path = x.Value })
            .Where(x => !String.IsNullOrWhiteSpace(x.Path))
            .ToList();
        if (settings.Locations.Count == 0)
            settings.Locations.Add(new CreatorMacroLocation { Name = "Default", Path = settings.MacroRoot });
        return settings;
    }
}

internal sealed class CreatorMacroLocation
{
    public string Name;
    public string Path;

    public override string ToString()
    {
        return Name;
    }
}

internal sealed class MacroCreatorForm : Form
{
    private readonly CreatorSettings _settings = CreatorSettings.Load();
    private readonly ComboBox _type = new ComboBox();
    private readonly TextBox _propertyType = new TextBox();
    private readonly ComboBox _saveLocation = new ComboBox();
    private readonly TextBox _title = new TextBox();
    private readonly TextBox _fileName = new TextBox();
    private readonly TextBox _category = new TextBox();
    private readonly TextBox _manufacturer = new TextBox();
    private readonly TextBox _family = new TextBox();
    private readonly TextBox _keywords = new TextBox();
    private readonly TextBox _description = new TextBox();
    private readonly Label _selectionInfo = new Label();
    private readonly Label _status = new Label();
    private object[] _selectedObjects;
    private string _lastSuggestedCategory = "";

    public MacroCreatorForm()
    {
        Text = "EPLAN Macro Creator";
        Width = 720;
        Height = 680;
        MinimumSize = new System.Drawing.Size(640, 600);
        StartPosition = FormStartPosition.CenterScreen;
        BuildControls();
        LoadSelection();
    }

    private void BuildControls()
    {
        var root = new TableLayoutPanel();
        root.Dock = DockStyle.Fill;
        root.AutoScroll = true;
        root.ColumnCount = 1;
        root.RowCount = 3;
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
        root.Padding = new Padding(12);
        Controls.Add(root);

        var fields = new TableLayoutPanel();
        fields.Dock = DockStyle.Top;
        fields.AutoSize = true;
        fields.ColumnCount = 3;
        fields.GrowStyle = TableLayoutPanelGrowStyle.AddRows;
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 145));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 105));
        root.Controls.Add(fields, 0, 0);

        fields.Controls.Add(new System.Windows.Forms.Label { Text = "Macro category", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
        _type.Dock = DockStyle.Fill;
        _type.DropDownStyle = ComboBoxStyle.DropDown;
        _type.Items.AddRange(new object[] { "BasicDevice", "PowerInput", "MCB", "MPCB", "Contactor", "TerminalBlock", "Motor", "Socket", "OtherCircuitBreaker", "PageMacro" });
        _type.Text = "BasicDevice";
        _type.TextChanged += delegate { TypeChanged(); };
        fields.Controls.Add(_type, 1, 0);
        fields.SetColumnSpan(_type, 2);

        AddField(fields, 1, "Type", _propertyType);
        fields.Controls.Add(new System.Windows.Forms.Label { Text = "Save location", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 2);
        _saveLocation.Dock = DockStyle.Fill;
        _saveLocation.DropDownStyle = ComboBoxStyle.DropDownList;
        foreach (var location in _settings.Locations)
            _saveLocation.Items.Add(location);
        if (_saveLocation.Items.Count > 0)
            _saveLocation.SelectedIndex = 0;
        _saveLocation.SelectedIndexChanged += delegate { UpdateLibraryPath(); };
        fields.Controls.Add(_saveLocation, 1, 2);
        fields.SetColumnSpan(_saveLocation, 2);

        AddField(fields, 3, "Display title", _title);
        AddField(fields, 4, "File name", _fileName);
        AddField(fields, 5, "Category", _category);
        AddField(fields, 6, "Manufacturer", _manufacturer);
        AddField(fields, 7, "Family", _family);
        AddField(fields, 8, "Search keywords", _keywords);

        fields.Controls.Add(new System.Windows.Forms.Label { Text = "Description", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 9);
        _description.Dock = DockStyle.Fill;
        _description.Multiline = true;
        _description.Height = 75;
        _description.ScrollBars = ScrollBars.Vertical;
        fields.Controls.Add(_description, 1, 9);
        fields.SetColumnSpan(_description, 2);

        var notes = new TableLayoutPanel();
        notes.Dock = DockStyle.Top;
        notes.AutoSize = true;
        notes.ColumnCount = 1;
        notes.RowCount = 3;
        notes.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        notes.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        notes.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(notes, 0, 1);
        _selectionInfo.AutoSize = true;
        _selectionInfo.MaximumSize = new System.Drawing.Size(640, 0);
        _selectionInfo.Padding = new Padding(0, 10, 0, 6);
        notes.Controls.Add(_selectionInfo, 0, 0);
        var path = new System.Windows.Forms.Label { Text = "Library: " + SelectedLocationPath(), AutoSize = true, Name = "LibraryPath" };
        path.MaximumSize = new System.Drawing.Size(640, 0);
        path.ForeColor = System.Drawing.Color.DimGray;
        notes.Controls.Add(path, 0, 1);
        var behavior = new System.Windows.Forms.Label {
            Text = "The selected EPLAN placements/pages form the macro. Existing macro files are never overwritten.",
            AutoSize = true, ForeColor = System.Drawing.Color.DimGray
        };
        behavior.MaximumSize = new System.Drawing.Size(640, 0);
        notes.Controls.Add(behavior, 0, 2);

        var footer = new TableLayoutPanel();
        footer.Dock = DockStyle.Fill;
        footer.ColumnCount = 3;
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        root.Controls.Add(footer, 0, 2);
        _status.Dock = DockStyle.Fill;
        _status.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
        footer.Controls.Add(_status, 0, 0);
        var refresh = new Button { Text = "Refresh selection", Dock = DockStyle.Fill };
        refresh.Click += delegate { LoadSelection(); };
        footer.Controls.Add(refresh, 1, 0);
        var create = new Button { Text = "Create macro", Dock = DockStyle.Fill };
        create.Click += delegate { CreateMacro(); };
        footer.Controls.Add(create, 2, 0);
    }

    private string SelectedLocationPath()
    {
        var location = _saveLocation.SelectedItem as CreatorMacroLocation;
        return location == null ? _settings.MacroRoot : location.Path;
    }

    private void UpdateLibraryPath()
    {
        var pathLabel = Controls.Find("LibraryPath", true).FirstOrDefault() as System.Windows.Forms.Label;
        if (pathLabel != null)
            pathLabel.Text = "Library: " + SelectedLocationPath();
    }

    private void AddField(TableLayoutPanel panel, int row, string labelText, Control editor)
    {
        panel.Controls.Add(new System.Windows.Forms.Label {
            Text = labelText, AutoSize = true, Anchor = AnchorStyles.Left
        }, 0, row);
        editor.Dock = DockStyle.Fill;
        panel.Controls.Add(editor, 1, row);
        panel.SetColumnSpan(editor, 2);
    }

    private void TypeChanged()
    {
        var type = _type.Text.Trim();
        if (type.Length == 0)
            return;
        if (_category.Text.Length == 0 || _category.Text == _lastSuggestedCategory)
        {
            _lastSuggestedCategory = DefaultCategory(type);
            _category.Text = _lastSuggestedCategory;
        }
    }

    private void LoadSelection()
    {
        try
        {
            _selectedObjects = MacroCreatorApi.GetSelection();
            var pages = MacroCreatorApi.FilterByType(_selectedObjects, "Eplan.EplApi.DataModel.Page");
            var placements = MacroCreatorApi.FilterPlacements(_selectedObjects);
            _selectionInfo.Text = "Selected " + placements.Length + " window placement(s) and "
                + pages.Length + " page(s). Choose PageMacro for pages; other types use placements.";
            _status.Text = "Selection refreshed.";
        }
        catch (Exception ex)
        {
            _selectedObjects = new object[0];
            _selectionInfo.Text = "Could not read the EPLAN selection.";
            _status.Text = ex.Message;
        }
    }

    private void CreateMacro()
    {
        var type = _type.Text.Trim();
        var title = _title.Text.Trim();
        var fileBase = SafeFileName(String.IsNullOrWhiteSpace(_fileName.Text) ? title : _fileName.Text);
        if (type.Length == 0 || title.Length == 0 || fileBase.Length == 0)
        {
            MessageBox.Show(this, "Enter a macro type, display title, and valid file name.", "Macro Creator",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var isPageMacro = String.Equals(type, "PageMacro", StringComparison.OrdinalIgnoreCase);
        var extension = isPageMacro ? ".emp" : ".ema";
        var outputRoot = SelectedLocationPath();
        var output = Path.Combine(outputRoot, fileBase + extension);
        if (File.Exists(output))
        {
            MessageBox.Show(this, "The file already exists. Choose a different name; overwriting is disabled:\r\n" + output,
                "Macro already exists", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var pages = MacroCreatorApi.FilterByType(_selectedObjects, "Eplan.EplApi.DataModel.Page");
        var placements = MacroCreatorApi.FilterPlacements(_selectedObjects);
        if ((isPageMacro && pages.Length == 0) || (!isPageMacro && placements.Length == 0))
        {
            MessageBox.Show(this, isPageMacro
                ? "Select one or more EPLAN pages before creating a page macro."
                : "Select one or more EPLAN placements before creating a window macro.",
                "Selection required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            Directory.CreateDirectory(outputRoot);
            var description = _description.Text.Trim();
            if (isPageMacro)
                MacroCreatorApi.CreatePageMacro(output, pages, description);
            else
                MacroCreatorApi.CreateWindowMacro(output, placements, description);

            var metadata = output + _settings.MetadataSuffix;
            try
            {
                WriteMetadata(metadata, type, title);
            }
            catch (Exception metadataError)
            {
                _status.Text = "Macro created, but metadata could not be saved: " + metadataError.Message;
                MessageBox.Show(this, "The macro was created at:\r\n" + output + "\r\n\r\n"
                    + "Its metadata sidecar was not saved:\r\n" + metadataError.Message,
                    "Metadata save failed", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            _status.Text = "Created " + output;
            MessageBox.Show(this, "Macro and searchable metadata created:\r\n" + output, "Macro created",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.GetBaseException().Message, "Macro creation failed",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void WriteMetadata(string path, string type, string title)
    {
        var fields = new Dictionary<string, string>();
        fields["Title"] = title;
        fields["MacroType"] = type;
        fields["Type"] = _propertyType.Text.Trim();
        fields["Category"] = String.IsNullOrWhiteSpace(_category.Text) ? DefaultCategory(type) : _category.Text.Trim();
        fields["Manufacturer"] = _manufacturer.Text.Trim();
        fields["Family"] = _family.Text.Trim();
        fields["Keywords"] = _keywords.Text.Trim();
        fields["Description"] = _description.Text.Trim();
        var content = new StringBuilder();
        content.AppendLine("[Macro]");
        foreach (var item in fields)
            content.AppendLine(item.Key + "=" + item.Value.Replace("\r", " ").Replace("\n", " "));
        File.WriteAllText(path, content.ToString(), new UTF8Encoding(false));
    }

    private static string SafeFileName(string value)
    {
        var result = value ?? "";
        foreach (var invalid in Path.GetInvalidFileNameChars())
            result = result.Replace(invalid, '_');
        return result.Trim().Trim('.', ' ');
    }

    private static string DefaultCategory(string type)
    {
        if (String.Equals(type, "MCB", StringComparison.OrdinalIgnoreCase)) return "Electrical/Circuit breakers/MCB";
        if (String.Equals(type, "MPCB", StringComparison.OrdinalIgnoreCase)) return "Electrical/Circuit breakers/MPCB";
        if (String.Equals(type, "OtherCircuitBreaker", StringComparison.OrdinalIgnoreCase)) return "Electrical/Circuit breakers/Other";
        if (String.Equals(type, "Contactor", StringComparison.OrdinalIgnoreCase)) return "Electrical/Control devices/Contactors";
        if (String.Equals(type, "Socket", StringComparison.OrdinalIgnoreCase)) return "Electrical/Devices/Sockets";
        if (String.Equals(type, "PageMacro", StringComparison.OrdinalIgnoreCase)) return "Page macros";
        return "Electrical/Devices/" + type;
    }
}

internal static class MacroCreatorApi
{
    private static Type FindType(string fullName)
    {
        foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
        {
            var type = assembly.GetType(fullName, false);
            if (type != null)
                return type;
        }
        throw new InvalidOperationException("EPLAN API type is not loaded: " + fullName);
    }

    public static object[] GetSelection()
    {
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        try
        {
            return GetSelectionLocked();
        }
        finally
        {
            lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
        }
    }

    private static object[] GetSelectionLocked()
    {
        var type = FindType("Eplan.EplApi.HEServices.SelectionSet");
        var selectionSet = Activator.CreateInstance(type);
        var property = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .First(p => p.Name == "SelectionRecursive" && p.GetIndexParameters().Length == 0);
        var selected = property.GetValue(selectionSet, null) as Array;
        if (selected == null)
            return new object[0];
        var result = new object[selected.Length];
        selected.CopyTo(result, 0);
        return result;
    }

    public static object[] FilterByType(object[] objects, string typeName)
    {
        var target = FindType(typeName);
        return (objects ?? new object[0]).Where(x => x != null && target.IsInstanceOfType(x)).ToArray();
    }

    public static object[] FilterPlacements(object[] objects)
    {
        var placementType = FindType("Eplan.EplApi.DataModel.Placement");
        var pageType = FindType("Eplan.EplApi.DataModel.Page");
        return (objects ?? new object[0]).Where(x => x != null && placementType.IsInstanceOfType(x)
            && !pageType.IsInstanceOfType(x)).ToArray();
    }

    public static void CreateWindowMacro(string path, object[] placements, string description)
    {
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        try
        {
            CreateWindowMacroLocked(path, placements, description);
        }
        finally
        {
            lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
        }
    }

    private static void CreateWindowMacroLocked(string path, object[] placements, string description)
    {
        var macroType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro");
        var placementType = FindType("Eplan.EplApi.DataModel.Placement");
        var array = Array.CreateInstance(placementType, placements.Length);
        for (var i = 0; i < placements.Length; i++)
            array.SetValue(placements[i], i);
        var representationType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro+Enums+RepresentationType");
        var multiLangStringType = FindType("Eplan.EplApi.Base.MultiLangString");
        var localizedDescription = Activator.CreateInstance(multiLangStringType);
        multiLangStringType.GetMethod("SetAsString", new[] { typeof(string) }).Invoke(localizedDescription, new object[] { description ?? "" });
        var create = macroType.GetMethods(BindingFlags.Public | BindingFlags.Instance)
            .First(m => m.Name == "Create" && m.GetParameters().Length == 5
                && m.GetParameters()[3].ParameterType == array.GetType());
        var macro = Activator.CreateInstance(macroType);
        create.Invoke(macro, new object[] { path,
            Enum.Parse(representationType, "MultiLine", true), 0, array, localizedDescription });
    }

    public static void CreatePageMacro(string path, object[] pages, string description)
    {
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        try
        {
            CreatePageMacroLocked(path, pages, description);
        }
        finally
        {
            lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
        }
    }

    private static void CreatePageMacroLocked(string path, object[] pages, string description)
    {
        var macroType = FindType("Eplan.EplApi.DataModel.MasterData.PageMacro");
        var pageType = FindType("Eplan.EplApi.DataModel.Page");
        var array = Array.CreateInstance(pageType, pages.Length);
        for (var i = 0; i < pages.Length; i++)
            array.SetValue(pages[i], i);
        var multiLangStringType = FindType("Eplan.EplApi.Base.MultiLangString");
        var localizedDescription = Activator.CreateInstance(multiLangStringType);
        multiLangStringType.GetMethod("SetAsString", new[] { typeof(string) }).Invoke(localizedDescription, new object[] { description ?? "" });
        var create = macroType.GetMethods(BindingFlags.Public | BindingFlags.Instance)
            .First(m => m.Name == "Create" && m.GetParameters().Length == 3);
        var macro = Activator.CreateInstance(macroType);
        create.Invoke(macro, new object[] { path, array, localizedDescription });
    }
}
