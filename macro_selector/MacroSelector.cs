using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using Eplan.EplApi.ApplicationFramework;

public sealed class EplanMacroSelectorAction
{
    private static MacroSelectorForm _activeForm;

    [DeclareAction("EplanMacroSelector_Show")]
    public void Execute()
    {
        try
        {
            if (_activeForm != null && !_activeForm.IsDisposed)
            {
                if (_activeForm.WindowState == FormWindowState.Minimized)
                    _activeForm.WindowState = FormWindowState.Normal;
                _activeForm.Activate();
                return;
            }
            var form = new MacroSelectorForm();
            _activeForm = form;
            form.FormClosed += delegate { if (_activeForm == form) _activeForm = null; };
            form.Show();
        }
        catch (Exception ex)
        {
            _activeForm = null;
            MessageBox.Show(ex.GetBaseException().Message, "EPLAN Macro Selector",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}

internal sealed class MacroRecord
{
    public string Path { get; set; }
    public string Title { get; set; }
    public string Type { get; set; }
    public string PropertyType { get; set; }
    public string Category { get; set; }
    public string PartNumber { get; set; }
    public string Manufacturer { get; set; }
    public string Family { get; set; }
    public string Keywords { get; set; }
    public string Description { get; set; }
    public string LocationName { get; set; }

    public override string ToString()
    {
        return Title + "  [" + Type + "]";
    }
}

internal sealed class MacroLibraryLocation
{
    public string Name;
    public string Path;

    public override string ToString()
    {
        return Name;
    }
}

internal sealed class MacroSlot
{
    public string Name;
    public string Type;
    public double X;
    public double Y;
}

internal sealed class MacroModule
{
    public string Id;
    public string Name;
    public List<MacroSlot> Slots = new List<MacroSlot>();

    public override string ToString()
    {
        return Name;
    }
}

internal sealed class MacroPageChoice
{
    public object Page;
    public string Name;

    public override string ToString()
    {
        return Name;
    }
}

internal sealed class MacroIni
{
    private readonly Dictionary<string, Dictionary<string, string>> _sections =
        new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

    public static MacroIni Read(string path)
    {
        var ini = new MacroIni();
        if (!File.Exists(path))
            return ini;

        string section = "General";
        ini._sections[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var raw in File.ReadAllLines(path, Encoding.UTF8))
        {
            var line = raw.Trim();
            if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#"))
                continue;
            if (line.StartsWith("[") && line.EndsWith("]"))
            {
                section = line.Substring(1, line.Length - 2).Trim();
                if (!ini._sections.ContainsKey(section))
                    ini._sections[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                continue;
            }
            var separator = line.IndexOf('=');
            if (separator <= 0)
                continue;
            if (!ini._sections.ContainsKey(section))
                ini._sections[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            ini._sections[section][line.Substring(0, separator).Trim()] = line.Substring(separator + 1).Trim();
        }
        return ini;
    }

    public string Get(string section, string key, string fallback)
    {
        Dictionary<string, string> values;
        string value;
        return _sections.TryGetValue(section, out values) && values.TryGetValue(key, out value)
            ? value
            : fallback;
    }

    public List<MacroLibraryLocation> GetLocations(string fallbackPath)
    {
        Dictionary<string, string> values;
        if (!_sections.TryGetValue("Locations", out values) || values.Count == 0)
            return new List<MacroLibraryLocation> {
                new MacroLibraryLocation { Name = "Default", Path = fallbackPath }
            };

        var locations = values.OrderBy(x => x.Key, StringComparer.OrdinalIgnoreCase)
            .Select(x => new MacroLibraryLocation { Name = x.Key, Path = x.Value })
            .Where(x => !String.IsNullOrWhiteSpace(x.Path))
            .ToList();
        return locations.Count == 0
            ? new List<MacroLibraryLocation> { new MacroLibraryLocation { Name = "Default", Path = fallbackPath } }
            : locations;
    }

    public List<MacroModule> GetModules()
    {
        var modules = new List<MacroModule>();
        foreach (var section in _sections.Keys.Where(x => x.StartsWith("Module:", StringComparison.OrdinalIgnoreCase)))
        {
            var module = new MacroModule();
            module.Id = section.Substring("Module:".Length);
            module.Name = Get(section, "Name", module.Id);
            var slotNames = Get(section, "Slots", "").Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var slotName in slotNames)
            {
                var name = slotName.Trim();
                var slot = new MacroSlot();
                slot.Name = name;
                slot.Type = Get(section, "Slot." + name + ".Type", name);
                double.TryParse(Get(section, "Slot." + name + ".X", "0"), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out slot.X);
                double.TryParse(Get(section, "Slot." + name + ".Y", "0"), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out slot.Y);
                module.Slots.Add(slot);
            }
            if (module.Slots.Count > 0)
                modules.Add(module);
        }
        return modules;
    }
}

internal sealed class MacroSelectorSettings
{
    public string ConfigPath;
    public string MacroRoot;
    public List<MacroLibraryLocation> Locations;
    public string MetadataSuffix;
    public string DefaultRepresentation;
    public string PageMacroNumeration;
    public int DefaultWindowVariant;
    public double InsertionX;
    public double InsertionY;
    public List<MacroModule> Modules;
    public MacroIni Ini;

    public static MacroSelectorSettings Load()
    {
        var envPath = Environment.GetEnvironmentVariable("EPLAN_MACRO_TOOLKIT_CFG");
        var configPath = String.IsNullOrWhiteSpace(envPath)
                    ? @"E:\eplan_files\eplan-mcp\dotnet\standalone\macro_selector\macro_selector.cfg"
                : envPath;
        var ini = MacroIni.Read(configPath);
        var settings = new MacroSelectorSettings();
        settings.ConfigPath = configPath;
        var fallbackRoot = ini.Get("General", "MacroRoot", @"E:\eplan_files\macros");
        settings.Locations = ini.GetLocations(fallbackRoot);
        settings.MacroRoot = settings.Locations.Count == 0 ? fallbackRoot : settings.Locations[0].Path;
        settings.MetadataSuffix = ini.Get("General", "MetadataSuffix", ".meta.cfg");
        settings.DefaultRepresentation = ini.Get("General", "DefaultRepresentation", "MultiLine");
        settings.PageMacroNumeration = ini.Get("General", "PageMacroNumeration", "Number");
        int.TryParse(ini.Get("General", "DefaultWindowVariant", "0"), out settings.DefaultWindowVariant);
        double.TryParse(ini.Get("General", "InsertionX", "50"), NumberStyles.Float,
            CultureInfo.InvariantCulture, out settings.InsertionX);
        double.TryParse(ini.Get("General", "InsertionY", "50"), NumberStyles.Float,
            CultureInfo.InvariantCulture, out settings.InsertionY);
        settings.Modules = ini.GetModules();
        settings.Ini = ini;
        return settings;
    }
}

internal sealed class MacroCatalog
{
    private readonly MacroSelectorSettings _settings;

    public MacroCatalog(MacroSelectorSettings settings)
    {
        _settings = settings;
    }

    public List<MacroRecord> Load()
    {
        var result = new List<MacroRecord>();
        var seenPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var location in _settings.Locations)
        {
            if (!Directory.Exists(location.Path))
                continue;
            foreach (var path in Directory.GetFiles(location.Path, "*.ema", SearchOption.AllDirectories)
                .Concat(Directory.GetFiles(location.Path, "*.emp", SearchOption.AllDirectories)))
            {
                if (!seenPaths.Add(Path.GetFullPath(path)))
                    continue;
                var record = ReadRecord(path);
                record.LocationName = location.Name;
                result.Add(record);
            }
        }
        return result.OrderBy(x => x.Title, StringComparer.CurrentCultureIgnoreCase).ToList();
    }

    public MacroRecord ReadRecord(string path)
    {
        var baseName = Path.GetFileNameWithoutExtension(path);
        var record = new MacroRecord();
        record.Path = path;
        record.Title = baseName;
        record.Type = String.Equals(Path.GetExtension(path), ".emp", StringComparison.OrdinalIgnoreCase)
            ? "PageMacro"
            : InferType(baseName);
        record.Category = InferCategory(record.Type);

        var sidecar = path + _settings.MetadataSuffix;
        var ini = MacroIni.Read(sidecar);
        record.Title = ini.Get("Macro", "Title", record.Title);
        record.Type = ini.Get("Macro", "MacroType", ini.Get("Macro", "Type", record.Type));
        record.PropertyType = ini.Get("Macro", "MacroType", "").Length == 0
            ? ""
            : ini.Get("Macro", "Type", "");
        record.Category = ini.Get("Macro", "Category", record.Category);
        record.PartNumber = ini.Get("Macro", "PartNumber", "");
        record.Manufacturer = ini.Get("Macro", "Manufacturer", "");
        record.Family = ini.Get("Macro", "Family", "");
        record.Keywords = ini.Get("Macro", "Keywords", "");
        record.Description = ini.Get("Macro", "Description", "");
        return record;
    }

    public static List<MacroRecord> Filter(IEnumerable<MacroRecord> records, string query, string category)
    {
        var text = (query ?? "").Trim();
        var requestedType = ExactType(text);
        var broadBreakers = String.Equals(category, "Circuit breakers", StringComparison.OrdinalIgnoreCase)
            || String.Equals(text, "Circuit breaker", StringComparison.OrdinalIgnoreCase)
            || String.Equals(text, "Circuit breakers", StringComparison.OrdinalIgnoreCase);
        var categoryFilter = broadBreakers ? "Circuit breakers" : category;
        if (requestedType.Length > 0)
            categoryFilter = requestedType;
        if (String.Equals(text, "Circuit breaker", StringComparison.OrdinalIgnoreCase)
            || String.Equals(text, "Circuit breakers", StringComparison.OrdinalIgnoreCase))
            text = "";

        return records.Where(record =>
            IsInCategory(record, categoryFilter)
            && (text.Length == 0 || Contains(record.Title, text) || Contains(record.Type, text)
                || Contains(record.PropertyType, text) || Contains(record.Category, text) || Contains(record.PartNumber, text)
                || Contains(record.Manufacturer, text) || Contains(record.Family, text)
                || Contains(record.Keywords, text) || Contains(record.Description, text)))
            .OrderBy(x => x.Title, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
    }

    public static List<MacroRecord> FilterByLocation(IEnumerable<MacroRecord> records, string query, string category,
        string locationName)
    {
        return Filter(records, query, category).Where(record =>
            String.IsNullOrWhiteSpace(locationName)
            || String.Equals(locationName, "All locations", StringComparison.OrdinalIgnoreCase)
            || String.Equals(record.LocationName, locationName, StringComparison.OrdinalIgnoreCase))
            .ToList();
    }

    public static string InferType(string name)
    {
        var value = (name ?? "").ToUpperInvariant();
        if (value.Contains("MPCB")) return "MPCB";
        if (value.Contains("MCB")) return "MCB";
        if (value.Contains("CONTACTOR")) return "Contactor";
        if (value.Contains("SOCKET")) return "Socket";
        if (value.Contains("MOTOR")) return "Motor";
        if (value.Contains("TERMINAL") || value.Contains("TB")) return "TerminalBlock";
        if (value.Contains("BREAKER") || value.Contains("CIRCUIT BREAKER")) return "OtherCircuitBreaker";
        return "Other";
    }

    public static string InferCategory(string type)
    {
        if (type == "MCB") return "Electrical/Circuit breakers/MCB";
        if (type == "MPCB") return "Electrical/Circuit breakers/MPCB";
        if (type == "OtherCircuitBreaker") return "Electrical/Circuit breakers/Other";
        if (type == "Contactor") return "Electrical/Control devices/Contactors";
        if (type == "Socket") return "Electrical/Devices/Sockets";
        if (type == "PageMacro") return "Page macros";
        return "Electrical/Devices/" + (type ?? "Other");
    }

    public static string ExactType(string text)
    {
        if (String.Equals(text, "MCB", StringComparison.OrdinalIgnoreCase)) return "MCB";
        if (String.Equals(text, "MPCB", StringComparison.OrdinalIgnoreCase)) return "MPCB";
        return "";
    }

    private static bool IsInCategory(MacroRecord record, string category)
    {
        if (String.IsNullOrWhiteSpace(category) || category == "All")
            return true;
        if (category == "Circuit breakers")
            return record.Type == "MCB" || record.Type == "MPCB" || record.Type == "OtherCircuitBreaker";
        if (category == "Other")
            return record.Type == "Other";
        return String.Equals(record.Type, category, StringComparison.OrdinalIgnoreCase)
            || String.Equals(record.Category, category, StringComparison.OrdinalIgnoreCase)
            || (record.Category ?? "").StartsWith(category + "/", StringComparison.OrdinalIgnoreCase);
    }

    private static bool Contains(string value, string query)
    {
        return (value ?? "").IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0;
    }
}

internal sealed class MacroSelectorForm : Form
{
    private MacroSelectorSettings _settings;
    private List<MacroRecord> _records;
    private readonly TreeView _categories = new TreeView();
    private readonly TextBox _search = new TextBox();
    private readonly DataGridView _results = new DataGridView();
    private readonly ComboBox _location = new ComboBox();
    private readonly ComboBox _page = new ComboBox();
    private readonly ComboBox _representation = new ComboBox();
    private readonly ComboBox _variant = new ComboBox();
    private readonly NumericUpDown _x = new NumericUpDown();
    private readonly NumericUpDown _y = new NumericUpDown();
    private readonly ComboBox _module = new ComboBox();
    private readonly TableLayoutPanel _slotPanel = new TableLayoutPanel();
    private readonly Label _detail = new Label();
    private readonly Label _status = new Label();
    private readonly Button _import = new Button();
    private readonly Dictionary<string, ComboBox> _slotChoices = new Dictionary<string, ComboBox>();

    public MacroSelectorForm()
    {
        _settings = MacroSelectorSettings.Load();
        _records = new MacroCatalog(_settings).Load();
        Text = "EPLAN Macro Selector";
        Width = 1080;
        Height = 720;
        MinimumSize = new System.Drawing.Size(900, 600);
        StartPosition = FormStartPosition.CenterScreen;
        BuildControls();
        PopulateLocations();
        PopulatePages();
        PopulateModules();
        RefreshResults();
    }

    private void BuildControls()
    {
        var root = new TableLayoutPanel();
        root.Dock = DockStyle.Fill;
        root.ColumnCount = 1;
        root.RowCount = 4;
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 270));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 190));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
        root.Padding = new Padding(8);
        Controls.Add(root);

        var browser = new TableLayoutPanel();
        browser.Dock = DockStyle.Fill;
        browser.ColumnCount = 2;
        browser.RowCount = 3;
        browser.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220));
        browser.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        browser.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        browser.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        browser.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.Controls.Add(browser, 0, 0);

        _search.Dock = DockStyle.Fill;
        _search.TextChanged += delegate { RefreshResults(); };
        browser.Controls.Add(new System.Windows.Forms.Label { Text = "Search", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 0, 0);
        browser.Controls.Add(_search, 1, 0);

        browser.Controls.Add(new System.Windows.Forms.Label { Text = "Macro location", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 0, 1);
        _location.Dock = DockStyle.Fill;
        _location.DropDownStyle = ComboBoxStyle.DropDownList;
        _location.SelectedIndexChanged += delegate { RefreshResults(); };
        browser.Controls.Add(_location, 1, 1);

        _categories.Dock = DockStyle.Fill;
        _categories.HideSelection = false;
        _categories.AfterSelect += delegate { RefreshResults(); };
        BuildCategories();
        browser.Controls.Add(_categories, 0, 2);

        _results.Dock = DockStyle.Fill;
        _results.ReadOnly = true;
        _results.AllowUserToAddRows = false;
        _results.AllowUserToDeleteRows = false;
        _results.MultiSelect = false;
        _results.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _results.AutoGenerateColumns = false;
        _results.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Macro", DataPropertyName = "Title", Width = 230 });
        _results.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Macro category", DataPropertyName = "Type", Width = 125 });
        _results.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Type", DataPropertyName = "PropertyType", Width = 130 });
        _results.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Manufacturer", DataPropertyName = "Manufacturer", Width = 130 });
        _results.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "File", DataPropertyName = "Path", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _results.SelectionChanged += delegate { ShowDetails(); RefreshVariantOptions(); };
        _results.CellDoubleClick += delegate { ImportSingle(); };
        browser.Controls.Add(_results, 1, 2);

        var insertOptions = new TableLayoutPanel();
        insertOptions.Dock = DockStyle.Fill;
        insertOptions.ColumnCount = 6;
        insertOptions.RowCount = 3;
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 125));
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 85));
        insertOptions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        insertOptions.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        insertOptions.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        insertOptions.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.Controls.Add(insertOptions, 0, 1);

        insertOptions.Controls.Add(new System.Windows.Forms.Label { Text = "Page / module target", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 0, 0);
        _page.Dock = DockStyle.Fill;
        _page.DropDownStyle = ComboBoxStyle.DropDownList;
        insertOptions.Controls.Add(_page, 1, 0);
        insertOptions.Controls.Add(new System.Windows.Forms.Label { Text = "Variant", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 2, 0);
        _variant.DropDownStyle = ComboBoxStyle.DropDownList;
        _variant.Dock = DockStyle.Fill;
        insertOptions.Controls.Add(_variant, 3, 0);
        insertOptions.Controls.Add(new System.Windows.Forms.Label { Text = "Representation", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 4, 0);
        _representation.DropDownStyle = ComboBoxStyle.DropDownList;
        _representation.Items.AddRange(new object[] { "MultiLine", "SingleLine", "Overview", "Graphics", "ArticlePlacement", "Functional" });
        var repIndex = _representation.Items.IndexOf(_settings.DefaultRepresentation);
        _representation.SelectedIndex = repIndex >= 0 ? repIndex : 0;
        _representation.SelectedIndexChanged += delegate { RefreshVariantOptions(); };
        insertOptions.Controls.Add(_representation, 5, 0);

        insertOptions.Controls.Add(new System.Windows.Forms.Label { Text = "Insertion point (mm)", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 0, 1);
        var coordinates = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
        _x.DecimalPlaces = 2;
        _x.Minimum = -100000;
        _x.Maximum = 100000;
        _x.Value = (decimal)_settings.InsertionX;
        _x.Width = 110;
        _y.DecimalPlaces = 2;
        _y.Minimum = -100000;
        _y.Maximum = 100000;
        _y.Value = (decimal)_settings.InsertionY;
        _y.Width = 110;
        coordinates.Controls.Add(new System.Windows.Forms.Label { Text = "X", AutoSize = true, Padding = new Padding(0, 6, 0, 0) });
        coordinates.Controls.Add(_x);
        coordinates.Controls.Add(new System.Windows.Forms.Label { Text = "Y", AutoSize = true, Padding = new Padding(8, 6, 0, 0) });
        coordinates.Controls.Add(_y);
        insertOptions.Controls.Add(coordinates, 1, 1);
        insertOptions.SetColumnSpan(coordinates, 3);
        insertOptions.Controls.Add(new System.Windows.Forms.Label { Text = "Assembly", Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft }, 4, 1);
        _module.DropDownStyle = ComboBoxStyle.DropDownList;
        _module.SelectedIndexChanged += delegate { BuildSlotChoices(); };
        insertOptions.Controls.Add(_module, 5, 1);

        _slotPanel.Dock = DockStyle.Fill;
        _slotPanel.AutoScroll = true;
        _slotPanel.ColumnCount = 4;
        _slotPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        _slotPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
        _slotPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        _slotPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140));
        _slotPanel.RowCount = 1;
        _slotPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        insertOptions.Controls.Add(_slotPanel, 0, 2);
        insertOptions.SetColumnSpan(_slotPanel, 6);

        var bottom = new TableLayoutPanel();
        bottom.Dock = DockStyle.Fill;
        bottom.ColumnCount = 2;
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 290));
        root.Controls.Add(bottom, 0, 2);
        _detail.Dock = DockStyle.Fill;
        _detail.AutoEllipsis = true;
        _detail.Padding = new Padding(4);
        bottom.Controls.Add(_detail, 0, 0);
        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        var preview = new Button { Text = "Preview selected", Width = 135, Dock = DockStyle.Fill };
        preview.Click += delegate { PreviewSelected(); };
        actions.Controls.Add(preview);
        _import.Text = "Import selected";
        _import.Width = 135;
        _import.Dock = DockStyle.Fill;
        _import.Click += delegate { ImportSingle(); };
        actions.Controls.Add(_import);
        bottom.Controls.Add(actions, 1, 0);

        var footer = new TableLayoutPanel();
        footer.Dock = DockStyle.Fill;
        footer.ColumnCount = 2;
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));
        root.Controls.Add(footer, 0, 3);
        _status.Dock = DockStyle.Fill;
        _status.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
        footer.Controls.Add(_status, 0, 0);
        var reload = new Button { Text = "Reload library", Dock = DockStyle.Fill };
        reload.Click += delegate { ReloadLibrary(); };
        footer.Controls.Add(reload, 1, 0);
    }

    private void BuildCategories()
    {
        _categories.Nodes.Clear();
        var all = _categories.Nodes.Add("All macros");
        all.Tag = "All";
        var breakers = all.Nodes.Add("Circuit breakers");
        breakers.Tag = "Circuit breakers";
        var mcb = breakers.Nodes.Add("MCB");
        mcb.Tag = "MCB";
        var mpcb = breakers.Nodes.Add("MPCB");
        mpcb.Tag = "MPCB";
        var otherBreakers = breakers.Nodes.Add("Other circuit breakers");
        otherBreakers.Tag = "OtherCircuitBreaker";
        var devices = all.Nodes.Add("Other devices");
        devices.Tag = "Electrical/Devices";
        foreach (var type in new[] { "BasicDevice", "PowerInput", "Contactor", "TerminalBlock", "Motor", "Socket", "Other" })
        {
            var node = devices.Nodes.Add(type);
            node.Tag = type;
        }
        var pages = all.Nodes.Add("Page macros");
        pages.Tag = "PageMacro";
        all.Expand();
        breakers.Expand();
        devices.Expand();
        _categories.SelectedNode = all;
    }

    private string SelectedCategory()
    {
        return _categories.SelectedNode == null ? "All" : Convert.ToString(_categories.SelectedNode.Tag);
    }

    private void PopulatePages()
    {
        _page.Items.Clear();
        foreach (var page in EplanMacroApi.GetProjectPages())
            _page.Items.Add(page);
        if (_page.Items.Count > 0)
            _page.SelectedIndex = 0;
    }

    private void PopulateLocations()
    {
        _location.Items.Clear();
        _location.Items.Add("All locations");
        foreach (var location in _settings.Locations)
            _location.Items.Add(location);
        _location.SelectedIndex = 0;
    }

    private void PopulateModules()
    {
        _module.Items.Clear();
        _module.Items.Add("(single macro)");
        foreach (var module in _settings.Modules)
            _module.Items.Add(module);
        _module.SelectedIndex = 0;
    }

    private void RefreshResults()
    {
        if (_results.IsDisposed)
            return;
        var category = SelectedCategory();
        var selectedLocation = _location.SelectedItem as MacroLibraryLocation;
        var filtered = MacroCatalog.FilterByLocation(_records, _search.Text, category,
            selectedLocation == null ? "All locations" : selectedLocation.Name);
        _results.DataSource = filtered;
        ShowDetails();
        var locationText = selectedLocation == null ? _settings.Locations.Count + " locations" :
            selectedLocation.Name + " (" + selectedLocation.Path + ")";
        _status.Text = filtered.Count + " result(s) in " + locationText;
    }

    private MacroRecord SelectedRecord()
    {
        return _results.CurrentRow == null ? null : _results.CurrentRow.DataBoundItem as MacroRecord;
    }

    private void ShowDetails()
    {
        var record = SelectedRecord();
        if (record == null)
        {
            _detail.Text = "";
            return;
        }
        _detail.Text = record.Description + Environment.NewLine + "Keywords: " + record.Keywords
            + Environment.NewLine + "Type: " + record.PropertyType + "   Location: " + record.LocationName
            + Environment.NewLine + ".ema insertion uses the active EPLAN editor page; page target is for .emp macros and assemblies."
            + Environment.NewLine + record.Path;
    }

    private void RefreshVariantOptions()
    {
        _variant.Items.Clear();
        var record = SelectedRecord();
        if (record == null)
        {
            _variant.Enabled = false;
            return;
        }
        if (String.Equals(Path.GetExtension(record.Path), ".emp", StringComparison.OrdinalIgnoreCase))
        {
            _variant.Items.Add("Not available for page macros");
            _variant.SelectedIndex = 0;
            _variant.Enabled = false;
            _detail.Text += Environment.NewLine
                + "This PageMacro insert API has no variant selector; placeholders are not used to swap nested macro variants.";
            return;
        }
        try
        {
            var variants = EplanMacroApi.GetWindowMacroVariants(record.Path, _representation.Text);
            foreach (var variant in variants)
                _variant.Items.Add(variant);
            if (_variant.Items.Count == 0)
            {
                _variant.Items.Add("No variant for this representation");
                _variant.SelectedIndex = 0;
                _variant.Enabled = false;
                _detail.Text += Environment.NewLine + "No variant is available for this representation.";
                return;
            }
            var defaultIndex = _variant.Items.IndexOf(_settings.DefaultWindowVariant);
            _variant.SelectedIndex = defaultIndex >= 0 ? defaultIndex : 0;
            _variant.Enabled = true;
        }
        catch (Exception ex)
        {
            _variant.Items.Add("Variant lookup failed");
            _variant.SelectedIndex = 0;
            _variant.Enabled = false;
            _detail.Text += Environment.NewLine + "Could not read macro variants: " + ex.GetBaseException().Message;
        }
    }

    private void ReloadLibrary()
    {
        try
        {
            _settings = MacroSelectorSettings.Load();
            _records = new MacroCatalog(_settings).Load();
            PopulateLocations();
            PopulatePages();
            PopulateModules();
            RefreshResults();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.GetBaseException().Message, "Macro library reload failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void BuildSlotChoices()
    {
        _slotPanel.Controls.Clear();
        _slotChoices.Clear();
        var module = _module.SelectedItem as MacroModule;
        if (module == null)
            return;
        _slotPanel.RowCount = module.Slots.Count;
        _slotPanel.RowStyles.Clear();
        for (var i = 0; i < module.Slots.Count; i++)
        {
            var slot = module.Slots[i];
            _slotPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            _slotPanel.Controls.Add(new System.Windows.Forms.Label {
                Text = slot.Name + " (" + slot.Type + ")", Dock = DockStyle.Fill,
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft
            }, 0, i);
            var choice = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
            foreach (var record in _records.Where(r => String.Equals(r.Type, slot.Type, StringComparison.OrdinalIgnoreCase)
                && String.Equals(Path.GetExtension(r.Path), ".ema", StringComparison.OrdinalIgnoreCase)))
                choice.Items.Add(record);
            if (choice.Items.Count > 0)
                choice.SelectedIndex = 0;
            _slotChoices[slot.Name] = choice;
            _slotPanel.Controls.Add(choice, 1, i);
            var offset = new System.Windows.Forms.Label {
                Text = "X " + slot.X.ToString(CultureInfo.InvariantCulture) + ", Y " + slot.Y.ToString(CultureInfo.InvariantCulture) + " mm",
                Dock = DockStyle.Fill, TextAlign = System.Drawing.ContentAlignment.MiddleLeft
            };
            _slotPanel.Controls.Add(offset, 2, i);
            var count = new System.Windows.Forms.Label {
                Text = choice.Items.Count + " option(s)", Dock = DockStyle.Fill,
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft
            };
            choice.SelectedIndexChanged += delegate { count.Text = choice.Items.Count + " option(s)"; };
            _slotPanel.Controls.Add(count, 3, i);
        }
    }

    private void ImportSingle()
    {
        if (_module.SelectedItem is MacroModule)
        {
            ImportModule((MacroModule)_module.SelectedItem);
            return;
        }
        var record = SelectedRecord();
        if (record == null)
        {
            MessageBox.Show(this, "Select a macro first.", "Macro Selector", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (String.Equals(Path.GetExtension(record.Path), ".ema", StringComparison.OrdinalIgnoreCase))
        {
            if (!_variant.Enabled || !(_variant.SelectedItem is int))
            {
                MessageBox.Show(this, "A valid variant for the selected representation could not be loaded.",
                    "Macro variant unavailable", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try
            {
                _status.Text = EplanMacroApi.StartInteractiveWindowMacro(record.Path, (int)_variant.SelectedItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.GetBaseException().Message, "Macro interaction could not start",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            return;
        }
        var pageChoice = _page.SelectedItem as MacroPageChoice;
        if (pageChoice == null)
        {
            MessageBox.Show(this, "No destination page is available. Open a project and select a page.", "Macro Selector",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        try
        {
            var result = EplanMacroApi.Insert(record, pageChoice.Page, _settings, _representation.Text,
                _settings.DefaultWindowVariant, (double)_x.Value, (double)_y.Value);
            _status.Text = result;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.GetBaseException().Message, "Macro import failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void PreviewSelected()
    {
        var record = SelectedRecord();
        if (record == null)
        {
            MessageBox.Show(this, "Select a macro first.", "Macro Selector",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        try
        {
            _status.Text = EplanMacroApi.ShowMacroPreview(record.Path);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.GetBaseException().Message, "Macro preview failed",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void ImportModule(MacroModule module)
    {
        var pageChoice = _page.SelectedItem as MacroPageChoice;
        if (pageChoice == null)
        {
            MessageBox.Show(this, "No destination page is available. Open a project and select a page.", "Macro Selector",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var choices = new List<KeyValuePair<MacroSlot, MacroRecord>>();
        foreach (var slot in module.Slots)
        {
            ComboBox combo;
            if (!_slotChoices.TryGetValue(slot.Name, out combo) || combo.SelectedItem == null)
            {
                MessageBox.Show(this, "Choose a macro for every slot. No matching " + slot.Type + " macro is available for " + slot.Name + ".",
                    "Incomplete assembly", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            choices.Add(new KeyValuePair<MacroSlot, MacroRecord>(slot, (MacroRecord)combo.SelectedItem));
        }
        var inserted = 0;
        try
        {
            foreach (var choice in choices)
            {
                var slot = choice.Key;
                var record = choice.Value;
                EplanMacroApi.Insert(record, pageChoice.Page, _settings, _representation.Text,
                    _settings.DefaultWindowVariant, (double)_x.Value + slot.X, (double)_y.Value + slot.Y);
                inserted++;
            }
            _status.Text = "Imported " + inserted + " component(s) for " + module.Name + ".";
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Assembly import stopped after " + inserted + " component(s). Earlier insertions remain in the project.\r\n\r\n"
                + ex.GetBaseException().Message, "Partial assembly import", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}

internal static class EplanMacroApi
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

    public static List<MacroPageChoice> GetProjectPages()
    {
        var result = new List<MacroPageChoice>();
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        try
        {
            var selectionSetType = FindType("Eplan.EplApi.HEServices.SelectionSet");
            var selectionSet = Activator.CreateInstance(selectionSetType);
            var project = selectionSetType.GetMethod("GetCurrentProject", new[] { typeof(bool) })
                .Invoke(selectionSet, new object[] { false });
            if (project == null)
                return result;
            var finderType = FindType("Eplan.EplApi.DataModel.DMObjectsFinder");
            var finder = Activator.CreateInstance(finderType, new[] { project });
            var filterType = FindType("Eplan.EplApi.DataModel.PagesFilter");
            var filter = Activator.CreateInstance(filterType);
            var pages = finderType.GetMethod("GetPages", new[] { filterType }).Invoke(finder, new[] { filter }) as Array;
            if (pages != null)
                foreach (var page in pages)
                    result.Add(new MacroPageChoice { Page = page, Name = PageName(page) });
        }
        finally
        {
            lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
        }
        return result;
    }

    public static string Insert(MacroRecord record, object page, MacroSelectorSettings settings,
        string representationName, int variant, double x, double y)
    {
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        try
        {
            if (String.Equals(Path.GetExtension(record.Path), ".emp", StringComparison.OrdinalIgnoreCase))
                return InsertPageMacro(record.Path, page, settings.PageMacroNumeration);
            InsertWindowMacro(record.Path, page, representationName, variant, x, y);
            return "Inserted " + Path.GetFileName(record.Path) + " on " + PageName(page) + ".";
        }
        finally
        {
            lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
        }
    }

    public static int[] GetWindowMacroVariants(string path, string representationName)
    {
        var lockingStepType = FindType("Eplan.EplApi.DataModel.LockingStep");
        var lockingStep = Activator.CreateInstance(lockingStepType);
        object macro = null;
        try
        {
            var macroType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro");
            macro = Activator.CreateInstance(macroType);
            macroType.GetMethod("Open", new[] { typeof(string) }).Invoke(macro, new object[] { path });
            var representationType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro+Enums+RepresentationType");
            var representation = Enum.Parse(representationType, representationName, true);
            var variants = macroType.GetMethod("GetVariants", new[] { representationType })
                .Invoke(macro, new[] { representation }) as int[];
            return variants ?? new int[0];
        }
        finally
        {
            try
            {
                var disposable = macro as IDisposable;
                if (disposable != null)
                    disposable.Dispose();
            }
            finally
            {
                lockingStepType.GetMethod("Dispose").Invoke(lockingStep, null);
            }
        }
    }

    public static string StartInteractiveWindowMacro(string path, int variant)
    {
        using (var context = new ActionCallingContext())
        {
            context.AddParameter("Name", "XMIaInsertMacro");
            context.AddParameter("filename", path);
            context.AddParameter("variant", variant.ToString(CultureInfo.InvariantCulture));
            if (!new CommandLineInterpreter().Execute("XGedStartInteractionAction", context))
                throw new InvalidOperationException("EPLAN did not start the macro insertion interaction.");
        }
        return "Insertion armed for " + Path.GetFileName(path)
            + ". Place it on the active EPLAN editor page; use EPLAN's Tab key to cycle variants if available.";
    }

    public static string ShowMacroPreview(string path)
    {
        using (var context = new ActionCallingContext())
        {
            context.AddParameter("MACRONAME", path);
            context.AddParameter("SHOW", "1");
            if (!new CommandLineInterpreter().Execute("XSDPreviewAction", context))
                throw new InvalidOperationException("EPLAN did not open the macro preview.");
        }
        return "Opened EPLAN's native preview for " + Path.GetFileName(path) + ".";
    }

    public static string PageName(object page)
    {
        var type = page.GetType();
        foreach (var property in type.GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            if (property.GetIndexParameters().Length == 0
                && (property.Name == "Name" || property.Name == "PageName"))
            {
                var value = property.GetValue(page, null);
                if (value != null)
                    return Convert.ToString(value);
            }
        }
        return page.ToString();
    }

    private static string InsertPageMacro(string path, object afterPage, string numerationName)
    {
        var insertType = FindType("Eplan.EplApi.HEServices.Insert");
        var projectProperty = afterPage.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .First(p => p.Name == "Project" && p.GetIndexParameters().Length == 0);
        var project = projectProperty.GetValue(afterPage, null);
        var numerationType = FindType("Eplan.EplApi.DataModel.MasterData.PageMacro+Enums+NumerationMode");
        var mode = Enum.Parse(numerationType, numerationName, true);
        var method = insertType.GetMethods().First(m => m.Name == "PageMacro"
            && m.GetParameters().Length == 5 && m.GetParameters()[0].ParameterType == typeof(string));
        var inserted = method.Invoke(Activator.CreateInstance(insertType),
            new[] { (object)path, afterPage, project, false, mode }) as Array;
        return "Inserted page macro " + Path.GetFileName(path) + " (" + (inserted == null ? 0 : inserted.Length) + " page(s)).";
    }

    private static void InsertWindowMacro(string path, object page, string representationName,
        int variant, double x, double y)
    {
        var insertType = FindType("Eplan.EplApi.HEServices.Insert");
        var representationType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro+Enums+RepresentationType");
        var moveType = FindType("Eplan.EplApi.HEServices.Insert+MoveKind");
        var numerationType = FindType("Eplan.EplApi.DataModel.MasterData.WindowMacro+Enums+NumerationMode");
        var pointType = FindType("Eplan.EplApi.Base.PointD");
        var point = Activator.CreateInstance(pointType, new object[] { x, y });
        var method = insertType.GetMethods().First(m => m.Name == "WindowMacro"
            && m.GetParameters().Length == 8
            && m.GetParameters()[0].ParameterType == typeof(string));
        var values = new object[]
        {
            path,
            Enum.Parse(representationType, representationName, true),
            variant,
            page,
            point,
            Enum.Parse(moveType, "Absolute"),
            Enum.Parse(numerationType, "None"),
            false
        };
        method.Invoke(Activator.CreateInstance(insertType), values);
    }
}
