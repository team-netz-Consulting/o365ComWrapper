using System.Runtime.InteropServices;
using O365ComWrapper.Registry;

namespace O365ComWrapper.Com;

public enum ComHostMode { Activation, Diagnostics, ElevatedDiagnostics }

// Native COM ABI: explicit IUnknown/IClassFactory/IDispatch vtables, no Office PIAs or generated Excel interfaces.
public sealed partial class DiagnosticServer : IDisposable
{
    private static readonly Guid UnknownId = new("00000000-0000-0000-C000-000000000046");
    private static readonly Guid FactoryId = new("00000001-0000-0000-C000-000000000046");
    private static readonly Guid DispatchId = new("00020400-0000-0000-C000-000000000046");
    private const int NoInterface = unchecked((int)0x80004002);
    private const int Unexpected = unchecked((int)0x8000FFFF);
    private const int UnknownName = unchecked((int)0x80020006);
    private const int MemberNotFound = unchecked((int)0x80020003);
    private const int ApplicationId = 0x94;
    private const int VersionId = 0x188;
    private const int VisibleId = 0x22E;
    private const int WorkbooksId = 0x23C;
    private const int QuitId = 0x12E;
    private const int AddId = 0xB5;
    private const int ActiveSheetId = 0x133;
    private const int ProtectContentsId = 0x124;
    private const int RangeId = 0xC5;
    private const int SelectId = 0xEB;
    private const int QueryTablesId = 0x56A;
    private const int NameId = 0x6E;
    private const int FieldNamesId = 0x630;
    private const int RowNumbersId = 0x631;
    private const int FillAdjacentFormulasId = 0x632;
    private const int PreserveFormattingId = 0x5DC;
    private const int RefreshOnFileOpenId = 0x5C7;
    private const int RefreshStyleId = 0x634;
    private const int SavePasswordId = 0x5C9;
    private const int SaveDataId = 0x2B4;
    private const int AdjustColumnWidthId = 0x5CD;
    private const int RefreshPeriodId = 0x729;
    private const int TextFileParseTypeId = 0x733;
    private const int RefreshId = 0x589;
    private int MemberId(nint self, string? name) => name?.ToUpperInvariant() switch
    {
        "APPLICATION" => ApplicationId,
        "VERSION" when instances[self].Application == 0 => VersionId,
        "VISIBLE" when instances[self].Application == 0 => VisibleId,
        "WORKBOOKS" when instances[self].Application == 0 => WorkbooksId,
        "QUIT" when instances[self].Application == 0 => QuitId,
        "ACTIVESHEET" when instances[self].Application == 0 => ActiveSheetId,
        "PROTECTCONTENTS" when instances[self].Worksheet => ProtectContentsId,
        "RANGE" when instances[self].Application == 0 => RangeId,
        "SELECT" when instances[self].Range is not null => SelectId,
        "QUERYTABLES" when instances[self].Worksheet => QueryTablesId,
        "NAME" when instances[self].QueryTable => NameId,
        "FIELDNAMES" when instances[self].QueryTable => FieldNamesId,
        "ROWNUMBERS" when instances[self].QueryTable => RowNumbersId,
        "FILLADJACENTFORMULAS" when instances[self].QueryTable => FillAdjacentFormulasId,
        "PRESERVEFORMATTING" when instances[self].QueryTable => PreserveFormattingId,
        "REFRESHONFILEOPEN" when instances[self].QueryTable => RefreshOnFileOpenId,
        "REFRESHSTYLE" when instances[self].QueryTable => RefreshStyleId,
        "SAVEPASSWORD" when instances[self].QueryTable => SavePasswordId,
        "SAVEDATA" when instances[self].QueryTable => SaveDataId,
        "ADJUSTCOLUMNWIDTH" when instances[self].QueryTable => AdjustColumnWidthId,
        "REFRESHPERIOD" when instances[self].QueryTable => RefreshPeriodId,
        "TEXTFILEPARSETYPE" when instances[self].QueryTable => TextFileParseTypeId,
        "REFRESH" when instances[self].QueryTable => RefreshId,
        "ADD" when instances[self].QueryTables => AddId,
        "ADD" when instances[self].Application != 0 && !instances[self].Workbook && !instances[self].Worksheet && !instances[self].QueryTable && instances[self].Range is null => AddId,
        _ when instances[self].QueryTable => TextOptionId(name),
        _ => -1
    };
    private readonly Log log;
    private readonly bool includeValues;
    private string reportedVersion = ProductInfo.Version;
    private readonly Settings? exportSettings;
    private TextRefreshExporter? exporter;
    private readonly List<Delegate> callbacks = [];
    private readonly Dictionary<nint, Instance> instances = [];
    private readonly List<nint> allocations = [];
    private nint dispatchTable;
    private nint factory;
    private uint cookie;
    private int locks;
    private long idleSince = Environment.TickCount64;
    private bool initialized;
    private bool shutdownLogged;
    private string stopReason = "NotStarted";
    private int createRequests;
    private int nameRequests;
    private int invokeRequests;
    private int typeInfoRequests;
    private sealed class Instance(bool factory)
    {
        public int References = 1;
        public bool Factory = factory;
        public bool Visible;
        public bool Closed;
        public nint Application;
        public nint Workbooks;
        public bool Workbook;
        public bool Worksheet;
        public nint Parent;
        public nint Sheet;
        public nint ActiveWorkbook;
        public DiagnosticRangeAddress? Range;
        public nint SelectedRange;
        public bool QueryTables;
        public nint QueryTablesCollection;
        public bool QueryTable;
        public string? Connection;
        public string? Sql;
        public nint Destination;
        public string? QueryName;
        public int QuerySequence;
        public bool FieldNames = true;
        public bool RowNumbers;
        public bool FillAdjacentFormulas;
        public bool PreserveFormatting = true;
        public bool RefreshOnFileOpen;
        public int RefreshStyle = 1; // Diagnostic initial mode: xlInsertDeleteCells.
        public bool SavePassword;
        public bool SaveData; // Diagnostic initial state; no data is saved.
        public bool AdjustColumnWidth = true;
        public int RefreshPeriod; // Diagnostic initial interval; no timer is scheduled.
        public int TextFileParseType = 1; // xlDelimited; diagnostic option only.
        public readonly Dictionary<int, object> TextOptions = [];
        public string? ExportPath;
        public bool ExportOpened;
        public ExportProgressWindow? Progress;
        public bool ProgressFinished;
    }
    private string ObjectKind(nint self) => instances[self].Factory ? "Factory" : instances[self].Application == 0 ? "Application" : instances[self].QueryTable ? "QueryTable" : instances[self].QueryTables ? "QueryTables" : instances[self].Range is not null ? "Range" : instances[self].Worksheet ? "Worksheet" : instances[self].Workbook ? "Workbook" : "Workbooks";
    private nint GetActiveSheet(nint application)
    {
        var root = instances[application];
        if (root.ActiveWorkbook == 0) return 0;
        var workbook = instances[root.ActiveWorkbook];
        if (workbook.Sheet == 0)
        {
            workbook.Sheet = Object(dispatchTable, false);
            var sheet = instances[workbook.Sheet];
            sheet.Application = application; sheet.Parent = root.ActiveWorkbook;
            sheet.Worksheet = true; sheet.References = 0;
            log.Write("COM.ActiveSheet", new { objectId = workbook.Sheet.ToInt64(), workbookId = root.ActiveWorkbook.ToInt64(), applicationId = application.ToInt64(), diagnosticOnly = true });
        }
        return workbook.Sheet;
    }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Query(nint self, ref Guid iid, out nint result);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate uint RefCount(nint self);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Create(nint self, nint outer, ref Guid iid, out nint result);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Lock(nint self, int take);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TypeCount(nint self, out uint count);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TypeInfo(nint self, uint index, uint lcid, out nint info);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int Names(nint self, ref Guid iid, nint names, uint count, uint lcid, nint ids);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int InvokeCall(nint self, int id, ref Guid iid, uint lcid, ushort flags, ref Parameters args, nint result, nint exception, nint argError);
    [StructLayout(LayoutKind.Sequential)] private struct Parameters { public nint Arguments; public nint NamedIds; public uint Count; public uint NamedCount; }
    [StructLayout(LayoutKind.Sequential)] private struct Message { public nint Hwnd; public uint Id; public nuint WParam; public nint LParam; public uint Time; public int X; public int Y; public uint Private; }

    public DiagnosticServer(Log log, bool includeValues, Settings? exportSettings = null)
    { this.log = log; this.includeValues = includeValues; this.exportSettings = exportSettings; }
    private nint Table(params Delegate[] entries)
    {
        var table = Marshal.AllocHGlobal(entries.Length * IntPtr.Size); allocations.Add(table);
        for (var i = 0; i < entries.Length; i++) { callbacks.Add(entries[i]); Marshal.WriteIntPtr(table, i * IntPtr.Size, Marshal.GetFunctionPointerForDelegate(entries[i])); }
        return table;
    }
    private nint Object(nint table, bool isFactory)
    {
        var pointer = Marshal.AllocHGlobal(IntPtr.Size); allocations.Add(pointer); Marshal.WriteIntPtr(pointer, table);
        instances.Add(pointer, new(isFactory)); return pointer;
    }
    private int QueryInterface(nint self, ref Guid iid, out nint result)
    {
        result = 0;
        try
        {
            var supported = iid == UnknownId || (instances[self].Factory ? iid == FactoryId : iid == DispatchId);
            log.Write("COM.QueryInterface", new { objectId = self.ToInt64(), iid, hresult = supported ? 0 : NoInterface });
            if (!supported) return NoInterface;
            AddRef(self); result = self; return 0;
        }
        catch { return Unexpected; }
    }
    private uint AddRef(nint self)
    {
        try
        {
            var instance = instances[self];
            if (instance.References == 0 && instance.Application != 0) AddRef(instance.Parent != 0 ? instance.Parent : instance.Application);
            if (instance.References == 0 && instance.Destination != 0) AddRef(instance.Destination);
            return (uint)++instance.References;
        }
        catch { return 0; }
    }
    private uint Release(nint self)
    {
        try
        {
            var instance = instances[self];
            if (instance.References > 0 && --instance.References == 0)
            {
                if (instance.Destination != 0) Release(instance.Destination);
                if (instance.Application != 0) Release(instance.Parent != 0 ? instance.Parent : instance.Application);
                else if (instance.Progress?.HasVisibleError != true) instance.Progress?.Dispose();
            }
            idleSince = Environment.TickCount64; return (uint)instance.References;
        }
        catch { return 0; }
    }
    private int CreateInstance(nint self, nint outer, ref Guid iid, out nint result)
    {
        result = 0;
        createRequests++;
        try
        {
            if (outer != 0) return unchecked((int)0x80040110); // CLASS_E_NOAGGREGATION
            var obj = Object(dispatchTable, false);
            var hr = QueryInterface(obj, ref iid, out result); Release(obj);
            if (hr == 0 && exporter is not null) instances[obj].Progress = new ExportProgressWindow(log);
            log.Write("COM.CreateInstance", new { iid, objectId = obj.ToInt64(), hresult = hr }); return hr;
        }
        catch { return Unexpected; }
    }
    private int LockServer(nint self, int take) { if (take != 0) locks++; else locks = Math.Max(0, locks - 1); idleSince = Environment.TickCount64; return 0; }
    private int GetTypeInfoCount(nint self, out uint count) { typeInfoRequests++; count = 0; log.Write("COM.GetTypeInfoCount", new { hresult = 0 }); return 0; }
    private int GetTypeInfo(nint self, uint index, uint lcid, out nint info) { typeInfoRequests++; info = 0; log.Write("COM.GetTypeInfo", new { index, lcid, hresult = unchecked((int)0x8002000B) }); return unchecked((int)0x8002000B); }
    private int GetNames(nint self, ref Guid iid, nint names, uint count, uint lcid, nint ids)
    {
        nameRequests++;
        try
        {
            if (iid != Guid.Empty) return unchecked((int)0x80020001);
            if (count is 0 or > 1024 || names == 0 || ids == 0) return unchecked((int)0x80070057);
            var requested = new string?[count];
            for (var i = 0; i < count; i++)
            {
                requested[i] = Marshal.PtrToStringUni(Marshal.ReadIntPtr(names, i * IntPtr.Size));
                // Add has one optional named parameter, Template.
                var member = MemberId(self, requested[0]);
                var parameter = member == AddId && instances[self].QueryTables ? requested[i]?.ToUpperInvariant() switch { "CONNECTION" => 0, "DESTINATION" => 1, "SQL" => 2, _ => -1 }
                    : member == RefreshId && string.Equals(requested[i], "BackgroundQuery", StringComparison.OrdinalIgnoreCase) ? 0
                    : member == AddId && string.Equals(requested[i], "Template", StringComparison.OrdinalIgnoreCase) ? 0
                    : member == RangeId && string.Equals(requested[i], "Cell1", StringComparison.OrdinalIgnoreCase) ? 0
                    : member == RangeId && string.Equals(requested[i], "Cell2", StringComparison.OrdinalIgnoreCase) ? 1 : -1;
                Marshal.WriteInt32(ids, i * 4, i == 0 ? member : parameter);
            }
            var hr = Enumerable.Range(0, (int)count).All(i => Marshal.ReadInt32(ids, i * 4) != -1) ? 0 : UnknownName;
            log.Write("COM.GetIDsOfNames", new { objectId = self.ToInt64(), objectKind = ObjectKind(self), names = requested, lcid, hresult = hr });
            return hr;
        }
        catch { return Unexpected; }
    }
    private static int ParseRangeArguments(ref Parameters args, List<int> named, out DiagnosticRangeAddress? address, nint argError)
    {
        address = null;
        if (args.Count is < 1 or > 2) return unchecked((int)0x8002000E);
        var slots = new (nint Pointer, int Index)[2];
        var size = IntPtr.Size == 8 ? 24 : 16;
        for (var i = 0; i < args.NamedCount; i++)
        {
            if (named[i] is < 0 or > 1 || slots[named[i]].Pointer != 0) return unchecked((int)0x80020004);
            slots[named[i]] = (args.Arguments + i * size, i);
        }
        var positional = (int)(args.Count - args.NamedCount);
        var free = Enumerable.Range(0, 2).Where(i => slots[i].Pointer == 0).ToArray();
        for (var i = 0; i < positional; i++)
        {
            var index = (int)args.NamedCount + positional - 1 - i;
            slots[free[i]] = (args.Arguments + index * size, index);
        }
        var cells = new string?[2];
        for (var i = 0; i < 2; i++)
        {
            var pointer = slots[i].Pointer;
            var type = pointer == 0 ? 0 : (ushort)Marshal.ReadInt16(pointer);
            var missing = pointer == 0 || type == 0 || type == 10 && Marshal.ReadInt32(pointer, 8) == unchecked((int)0x80020004);
            if (missing) { if (i == 0) return unchecked((int)0x8002000F); continue; }
            if (type != 8)
            {
                if (argError != 0) Marshal.WriteInt32(argError, slots[i].Index);
                return unchecked((int)0x80020005);
            }
            var bstr = Marshal.ReadIntPtr(pointer, 8);
            cells[i] = bstr == 0 ? "" : Marshal.PtrToStringBSTR(bstr);
        }
        try { address = DiagnosticRangeAddress.Parse(cells[0]!, cells[1]); return 0; }
        catch (ArgumentException) { return unchecked((int)0x80070057); }
    }
    private int ParseQueryArguments(nint self, ref Parameters args, List<int> named, out string? connection, out nint destination, out string? sql, nint argError)
    {
        connection = sql = null; destination = 0;
        if (args.Count is < 2 or > 3) return unchecked((int)0x8002000E);
        var slots = new (nint Pointer, int Index)[3];
        var size = IntPtr.Size == 8 ? 24 : 16;
        for (var i = 0; i < args.NamedCount; i++)
        {
            if (named[i] is < 0 or > 2 || slots[named[i]].Pointer != 0) return unchecked((int)0x80020004);
            slots[named[i]] = (args.Arguments + i * size, i);
        }
        var positional = (int)(args.Count - args.NamedCount);
        var free = Enumerable.Range(0, 3).Where(i => slots[i].Pointer == 0).ToArray();
        for (var i = 0; i < positional; i++)
        {
            var index = (int)args.NamedCount + positional - 1 - i;
            slots[free[i]] = (args.Arguments + index * size, index);
        }
        for (var i = 0; i < 3; i++)
        {
            var pointer = slots[i].Pointer;
            var type = pointer == 0 ? 0 : (ushort)Marshal.ReadInt16(pointer);
            var missing = pointer == 0 || type == 0 || type == 10 && Marshal.ReadInt32(pointer, 8) == unchecked((int)0x80020004);
            if (missing) { if (i < 2) return unchecked((int)0x8002000F); continue; }
            if (type != (i == 1 ? 9 : 8))
            {
                if (argError != 0) Marshal.WriteInt32(argError, slots[i].Index);
                return unchecked((int)0x80020005);
            }
            var value = Marshal.ReadIntPtr(pointer, 8);
            if (i == 1)
            {
                if (value == 0 || !instances.TryGetValue(value, out var range) || range.Range is null)
                {
                    if (argError != 0) Marshal.WriteInt32(argError, slots[i].Index);
                    return unchecked((int)0x80020005);
                }
                if (range.Parent != instances[self].Parent) return unchecked((int)0x800A03EC);
                destination = value;
            }
            else
            {
                var text = value == 0 ? "" : Marshal.PtrToStringBSTR(value);
                if (text.Length > 32768 || text.Contains('\0')) return unchecked((int)0x80070057);
                if (i == 0) { if (string.IsNullOrWhiteSpace(text)) return unchecked((int)0x80070057); connection = text; }
                else sql = text;
            }
        }
        return 0;
    }
    private int Invoke(nint self, int id, ref Guid iid, uint lcid, ushort flags, ref Parameters args, nint result, nint exception, nint argError)
    {
        invokeRequests++;
        try
        {
            if (iid != Guid.Empty) return unchecked((int)0x80020001);
            if (args.Count > 1024 || args.NamedCount > args.Count) return unchecked((int)0x80070057);
            if ((args.Count > 0 && args.Arguments == 0) || (args.NamedCount > 0 && args.NamedIds == 0)) return unchecked((int)0x80070057);
            var types = new List<ushort>(); var values = new List<object?>(); var named = new List<int>();
            for (var i = 0; i < args.Count; i++)
            {
                var variant = args.Arguments + i * (IntPtr.Size == 8 ? 24 : 16);
                types.Add((ushort)Marshal.ReadInt16(variant));
                // Raw argument order is reversed (COM DISPPARAMS). Values are explicit opt-in only.
                if (includeValues) values.Add(Marshal.GetObjectForNativeVariant(variant));
            }
            for (var i = 0; i < args.NamedCount; i++) named.Add(Marshal.ReadInt32(args.NamedIds, i * 4));
            if (result != 0) for (var i = 0; i < (IntPtr.Size == 8 ? 24 : 16); i++) Marshal.WriteByte(result, i, 0);
            var hr = MemberNotFound;
            var application = instances[self].Application == 0 ? self : instances[self].Application;
            var root = instances[application];
            if (instances[self].QueryTable && id == RefreshId)
                return InvokeRefresh(self, application, flags, ref args, result, argError, root.Closed, lcid);
            if (instances[self].QueryTable && TextOptionsById.TryGetValue(id, out var textOption))
                return InvokeTextOption(self, textOption, flags, ref args, result, argError, root.Closed, lcid);
            var supported = id == ApplicationId || instances[self].Application == 0 && id is VersionId or VisibleId or WorkbooksId or QuitId or ActiveSheetId or RangeId
                || instances[self].Application != 0 && !instances[self].Workbook && !instances[self].Worksheet && !instances[self].QueryTable && instances[self].Range is null && id == AddId
                || instances[self].Worksheet && id is ProtectContentsId or QueryTablesId || instances[self].Range is not null && id == SelectId
                || instances[self].QueryTable && id is NameId or FieldNamesId or RowNumbersId or FillAdjacentFormulasId or PreserveFormattingId or RefreshOnFileOpenId or RefreshStyleId or SavePasswordId or SaveDataId or AdjustColumnWidthId or RefreshPeriodId or TextFileParseTypeId;
            DiagnosticRangeAddress? rangeAddress = null;
            string? queryConnection = null, querySql = null;
            nint queryDestination = 0;
            bool? newBoolean = null;
            string? newQueryName = null;
            int? newRefreshStyle = null;
            int? newRefreshPeriod = null;
            int? newTextFileParseType = null;
            if (supported && id is not (QuitId or AddId or RangeId or SelectId) && flags is 2 or 3)
                hr = args.Count != 0 ? unchecked((int)0x8002000E) : 0; // DISP_E_BADPARAMCOUNT
            if (supported && id == QuitId && flags is 1 or 3)
                hr = args.Count != 0 ? unchecked((int)0x8002000E) : 0;
            if (supported && id == SelectId && flags is 1 or 3)
                hr = args.Count != 0 ? unchecked((int)0x8002000E)
                    : instances[instances[self].Parent].Parent != root.ActiveWorkbook ? unchecked((int)0x800A03EC) : 0;
            if (supported && id == RangeId && flags is 2 or 3)
            {
                hr = ParseRangeArguments(ref args, named, out rangeAddress, argError);
                if (hr == 0 && root.ActiveWorkbook == 0) hr = unchecked((int)0x800A03EC);
            }
            if (supported && id == AddId && instances[self].QueryTables && flags is 1 or 3)
                hr = ParseQueryArguments(self, ref args, named, out queryConnection, out queryDestination, out querySql, argError);
            if (supported && id == AddId && !instances[self].QueryTables && flags is 1 or 3)
            {
                if (args.Count > 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 0 && named[0] != 0) hr = unchecked((int)0x80020004);
                else if (args.Count == 0 || types[0] is 0 or 8 or 2 or 3 || types[0] == 10 && Marshal.ReadInt32(args.Arguments, 8) == unchecked((int)0x80020004)) hr = 0;
                else
                {
                    hr = unchecked((int)0x80020005);
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
            }
            if (supported && id is VisibleId or FieldNamesId or RowNumbersId or FillAdjacentFormulasId or PreserveFormattingId or RefreshOnFileOpenId or SavePasswordId or SaveDataId or AdjustColumnWidthId && flags == 4)
            {
                if (args.Count != 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 1 || named[0] != -3) hr = unchecked((int)0x80020004); // DISP_E_PARAMNOTFOUND
                else if (types[0] != 11 || Marshal.ReadInt16(args.Arguments, 8) is not (0 or -1))
                {
                    hr = unchecked((int)0x80020005); // DISP_E_TYPEMISMATCH
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
                else { newBoolean = Marshal.ReadInt16(args.Arguments, 8) != 0; hr = 0; }
            }
            if (supported && id == NameId && flags == 4)
            {
                if (args.Count != 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 1 || named[0] != -3) hr = unchecked((int)0x80020004);
                else if (types[0] != 8)
                {
                    hr = unchecked((int)0x80020005);
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
                else
                {
                    var bstr = Marshal.ReadIntPtr(args.Arguments, 8);
                    var name = bstr == 0 ? "" : Marshal.PtrToStringBSTR(bstr);
                    if (string.IsNullOrWhiteSpace(name) || name.Length > 255 || name.Contains('\0')) hr = unchecked((int)0x80070057);
                    else { newQueryName = name; hr = 0; }
                }
            }
            if (supported && id == RefreshStyleId && flags == 4)
            {
                if (args.Count != 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 1 || named[0] != -3) hr = unchecked((int)0x80020004);
                else if (types[0] is not (2 or 3))
                {
                    hr = unchecked((int)0x80020005);
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
                else
                {
                    var value = types[0] == 2 ? Marshal.ReadInt16(args.Arguments, 8) : Marshal.ReadInt32(args.Arguments, 8);
                    if (value is not (0 or 1 or 2)) hr = unchecked((int)0x80070057);
                    else { newRefreshStyle = value; hr = 0; }
                }
            }
            if (supported && id == TextFileParseTypeId && flags == 4)
            {
                if (args.Count != 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 1 || named[0] != -3) hr = unchecked((int)0x80020004);
                else if (types[0] is not (2 or 3))
                {
                    hr = unchecked((int)0x80020005);
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
                else
                {
                    var value = types[0] == 2 ? Marshal.ReadInt16(args.Arguments, 8) : Marshal.ReadInt32(args.Arguments, 8);
                    if (value is not (1 or 2)) hr = unchecked((int)0x80070057);
                    else { newTextFileParseType = value; hr = 0; }
                }
            }
            if (supported && id == RefreshPeriodId && flags == 4)
            {
                if (args.Count != 1) hr = unchecked((int)0x8002000E);
                else if (args.NamedCount != 1 || named[0] != -3) hr = unchecked((int)0x80020004);
                else if (types[0] is not (2 or 3))
                {
                    hr = unchecked((int)0x80020005);
                    if (argError != 0) Marshal.WriteInt32(argError, 0);
                }
                else
                {
                    var value = types[0] == 2 ? Marshal.ReadInt16(args.Arguments, 8) : Marshal.ReadInt32(args.Arguments, 8);
                    if (value < 0 || value > 32767) hr = unchecked((int)0x80070057);
                    else { newRefreshPeriod = value; hr = 0; }
                }
            }
            if (root.Closed && id != QuitId) { hr = unchecked((int)0x800401FD); newBoolean = null; newQueryName = null; newRefreshStyle = null; newRefreshPeriod = null; newTextFileParseType = null; } // CO_E_OBJNOTCONNECTED
            log.Write("COM.Invoke", new { objectId = self.ToInt64(), objectKind = ObjectKind(self), dispid = id, flags, lcid, types, named, values = includeValues ? values : null, hresult = hr });
            if (newRefreshStyle is not null)
            {
                instances[self].RefreshStyle = newRefreshStyle.Value;
                log.Write("COM.QueryTable.RefreshStyle", new { objectId = self.ToInt64(), requested = newRefreshStyle.Value, diagnosticOnly = true });
                return 0;
            }
            if (newTextFileParseType is not null)
            {
                instances[self].TextFileParseType = newTextFileParseType.Value;
                log.Write("COM.QueryTable.TextFileParseType", new { objectId = self.ToInt64(), requested = newTextFileParseType.Value, diagnosticOnly = true });
                return 0;
            }
            if (newRefreshPeriod is not null)
            {
                instances[self].RefreshPeriod = newRefreshPeriod.Value;
                log.Write("COM.QueryTable.RefreshPeriod", new { objectId = self.ToInt64(), requested = newRefreshPeriod.Value, diagnosticOnly = true });
                return 0;
            }
            if (newQueryName is not null)
            {
                instances[self].QueryName = newQueryName;
                log.Write("COM.QueryTable.Name", new { objectId = self.ToInt64(), length = newQueryName.Length, name = includeValues ? newQueryName : null, diagnosticOnly = true });
                return 0;
            }
            if (hr == 0 && id == AddId && instances[self].QueryTables)
            {
                var query = Object(dispatchTable, false);
                var item = instances[query];
                item.Application = application; item.Parent = self; item.QueryTable = true;
                item.Connection = queryConnection; item.Sql = querySql; item.Destination = queryDestination; item.References = 0;
                item.QueryName = "QueryTable" + (++instances[self].QuerySequence).ToString(System.Globalization.CultureInfo.InvariantCulture);
                var connectionKind = new[] { "TEXT", "URL", "ODBC", "OLEDB", "FINDER" }.FirstOrDefault(kind => queryConnection!.StartsWith(kind + ";", StringComparison.OrdinalIgnoreCase)) ?? "Other";
                var source = connectionKind == "TEXT" ? queryConnection![5..].Trim('"') : "";
                var sourceFile = source.Length == 0 ? null : source[(source.LastIndexOfAny(['\\', '/']) + 1)..];
                log.Write("COM.QueryTables.Add", new { objectId = query.ToInt64(), queryTablesId = self.ToInt64(), worksheetId = instances[self].Parent.ToInt64(), connectionKind, sourceFile, destinationObjectId = queryDestination.ToInt64(), destination = instances[queryDestination].Range!.ToString(), hasSql = querySql is not null, diagnosticOnly = true, imported = false });
                if (result != 0) { AddRef(query); Marshal.WriteInt16(result, 9); Marshal.WriteIntPtr(result, 8, query); }
                return 0;
            }
            if (hr == 0 && id == SelectId)
            {
                root.SelectedRange = self; // Weak model reference; no additional reference cycle.
                log.Write("COM.Range.Select", new { objectId = self.ToInt64(), worksheetId = instances[self].Parent.ToInt64(), address = instances[self].Range!.ToString(), diagnosticOnly = true });
                return 0; // Diagnostic command returns VT_EMPTY; no UI or cell data changes.
            }
            if (hr == 0 && id == RangeId)
            {
                var sheet = GetActiveSheet(application);
                var range = Object(dispatchTable, false);
                instances[range].Application = application; instances[range].Parent = sheet;
                instances[range].Range = rangeAddress; instances[range].References = 0;
                log.Write("COM.Range", new { objectId = range.ToInt64(), worksheetId = sheet.ToInt64(), address = rangeAddress!.ToString(), diagnosticOnly = true });
                if (result != 0)
                {
                    AddRef(range); Marshal.WriteInt16(result, 9); Marshal.WriteIntPtr(result, 8, range);
                }
                return 0;
            }
            if (hr == 0 && id == AddId)
            {
                var workbook = Object(dispatchTable, false);
                instances[workbook].Application = application;
                instances[workbook].Workbook = true;
                instances[workbook].References = 0;
                root.ActiveWorkbook = workbook; // Weak model reference; native state lives until host shutdown.
                root.SelectedRange = 0;
                log.Write("COM.Workbooks.Add", new { objectId = workbook.ToInt64(), workbooksId = self.ToInt64(), applicationId = application.ToInt64(), templateType = types.FirstOrDefault(), argumentCount = args.Count, diagnosticOnly = true, templateImported = false });
                if (result != 0)
                {
                    AddRef(workbook);
                    Marshal.WriteInt16(result, 9);
                    Marshal.WriteIntPtr(result, 8, workbook);
                }
                return 0;
            }
            if (hr == 0 && id == QuitId)
            {
                root.Closed = true; root.Visible = false; root.SelectedRange = 0;
                if (root.Progress?.HasVisibleError != true) root.Progress?.Dispose();
                log.Write("COM.Quit", new { objectId = application.ToInt64(), diagnosticOnly = true });
                return 0;
            }
            if (newBoolean is not null)
            {
                if (id == FieldNamesId) instances[self].FieldNames = newBoolean.Value;
                else if (id == RowNumbersId) instances[self].RowNumbers = newBoolean.Value;
                else if (id == FillAdjacentFormulasId) instances[self].FillAdjacentFormulas = newBoolean.Value;
                else if (id == PreserveFormattingId) instances[self].PreserveFormatting = newBoolean.Value;
                else if (id == RefreshOnFileOpenId) instances[self].RefreshOnFileOpen = newBoolean.Value;
                else if (id == SavePasswordId) instances[self].SavePassword = newBoolean.Value;
                else if (id == SaveDataId) instances[self].SaveData = newBoolean.Value;
                else if (id == AdjustColumnWidthId) instances[self].AdjustColumnWidth = newBoolean.Value;
                else instances[self].Visible = newBoolean.Value;
                // In export mode Visible may hand a completed workbook to Calc.
                var name = id switch { FieldNamesId => "COM.QueryTable.FieldNames", RowNumbersId => "COM.QueryTable.RowNumbers", FillAdjacentFormulasId => "COM.QueryTable.FillAdjacentFormulas", PreserveFormattingId => "COM.QueryTable.PreserveFormatting", RefreshOnFileOpenId => "COM.QueryTable.RefreshOnFileOpen", SavePasswordId => "COM.QueryTable.SavePassword", SaveDataId => "COM.QueryTable.SaveData", AdjustColumnWidthId => "COM.QueryTable.AdjustColumnWidth", _ => "COM.Visible" };
                log.Write(name, new { objectId = self.ToInt64(), requested = newBoolean.Value, diagnosticOnly = true });
                if (id == VisibleId && newBoolean.Value) OpenCompletedWorkbooks(application);
                return 0;
            }
            if (hr == 0 && result != 0)
            {
                if (id == RefreshStyleId)
                {
                    Marshal.WriteInt16(result, 3); // VT_I4 enumeration value
                    Marshal.WriteInt32(result, 8, instances[self].RefreshStyle);
                    return 0;
                }
                if (id == TextFileParseTypeId)
                {
                    Marshal.WriteInt16(result, 3); // VT_I4 enumeration value
                    Marshal.WriteInt32(result, 8, instances[self].TextFileParseType);
                    return 0;
                }
                if (id == RefreshPeriodId)
                {
                    Marshal.WriteInt16(result, 3); // VT_I4 interval in minutes
                    Marshal.WriteInt32(result, 8, instances[self].RefreshPeriod);
                    return 0;
                }
                if (id == NameId)
                {
                    var name = Marshal.StringToBSTR(instances[self].QueryName!);
                    Marshal.WriteInt16(result, 8); Marshal.WriteIntPtr(result, 8, name);
                    return 0;
                }
                if (id == ProtectContentsId)
                {
                    Marshal.WriteInt16(result, 11); // VT_BOOL: newly created diagnostic sheets are unprotected.
                    Marshal.WriteInt16(result, 8, 0);
                    return 0;
                }
                if (id is VisibleId or FieldNamesId or RowNumbersId or FillAdjacentFormulasId or PreserveFormattingId or RefreshOnFileOpenId or SavePasswordId or SaveDataId or AdjustColumnWidthId)
                {
                    Marshal.WriteInt16(result, 11); // VT_BOOL
                    var value = id switch { FieldNamesId => instances[self].FieldNames, RowNumbersId => instances[self].RowNumbers, FillAdjacentFormulasId => instances[self].FillAdjacentFormulas, PreserveFormattingId => instances[self].PreserveFormatting, RefreshOnFileOpenId => instances[self].RefreshOnFileOpen, SavePasswordId => instances[self].SavePassword, SaveDataId => instances[self].SaveData, AdjustColumnWidthId => instances[self].AdjustColumnWidth, _ => instances[self].Visible };
                    Marshal.WriteInt16(result, 8, (short)(value ? -1 : 0));
                    return 0;
                }
                if (id == VersionId)
                {
                    // A manual diagnostic override tests the client's version branch; see activation log.
                    var version = Marshal.StringToBSTR(reportedVersion);
                    Marshal.WriteInt16(result, 8); // VT_BSTR; ownership passes to VariantClear.
                    Marshal.WriteIntPtr(result, 8, version);
                    return 0;
                }
                var target = application;
                if (id == QueryTablesId)
                {
                    var worksheet = instances[self];
                    if (worksheet.QueryTablesCollection == 0)
                    {
                        worksheet.QueryTablesCollection = Object(dispatchTable, false);
                        var collection = instances[worksheet.QueryTablesCollection];
                        collection.Application = application; collection.Parent = self;
                        collection.QueryTables = true; collection.References = 0;
                        log.Write("COM.QueryTables", new { objectId = worksheet.QueryTablesCollection.ToInt64(), worksheetId = self.ToInt64(), applicationId = application.ToInt64(), diagnosticOnly = true });
                    }
                    target = worksheet.QueryTablesCollection;
                }
                if (id == ActiveSheetId)
                {
                    Marshal.WriteInt16(result, 9); // No workbook: VT_DISPATCH/null (Nothing).
                    target = GetActiveSheet(application);
                    if (target == 0) return 0;
                }
                if (id == WorkbooksId)
                {
                    if (root.Workbooks == 0)
                    {
                        root.Workbooks = Object(dispatchTable, false);
                        instances[root.Workbooks].Application = application;
                        instances[root.Workbooks].References = 0; // Weak cache; each live child holds the application.
                        log.Write("COM.Workbooks", new { objectId = root.Workbooks.ToInt64(), applicationId = application.ToInt64(), diagnosticOnly = true });
                    }
                    target = root.Workbooks;
                }
                AddRef(target);
                Marshal.WriteInt16(result, 9); // VT_DISPATCH
                Marshal.WriteIntPtr(result, 8, target);
            }
            return hr;
        }
        catch (Exception ex)
        {
            if (instances.TryGetValue(self, out var instance))
            {
                var root = instance.Application == 0 ? instance : instances[instance.Application];
                root.Progress?.Fail(ex.Message);
            }
            log.Write("COM.InvokeError", new { ex.Message, hresult = Unexpected }); return Unexpected;
        }
    }
    public static void ValidateHostMode(bool elevated, ComHostMode mode)
    {
        if (!Enum.IsDefined(mode)) throw new ArgumentOutOfRangeException(nameof(mode));
        if (elevated && mode == ComHostMode.Diagnostics)
            throw new UnauthorizedAccessException("Für einen Administrator-Diagnosetest --diagnose --allow-elevated-diagnostics verwenden. Für den Export --serve --excel starten.");
    }
    public void Run(bool excel, int? idleSeconds = null, ComHostMode mode = ComHostMode.Activation, string? diagnosticExcelVersion = null)
    {
        var elevated = Security.IsAdministrator();
        ValidateHostMode(elevated, mode);
        if (diagnosticExcelVersion is not null && (mode == ComHostMode.Activation || diagnosticExcelVersion != "16.0"))
            throw new ArgumentException("Die Versionsvorgabe 16.0 ist nur im manuellen Diagnosemodus zulässig.");
        exporter = mode == ComHostMode.Activation && exportSettings is not null ? new TextRefreshExporter(exportSettings, log) : null;
        reportedVersion = diagnosticExcelVersion ?? (excel && exporter is not null ? "16.0" : ProductInfo.Version);
        var timeout = idleSeconds ?? DiagnosticArguments.DefaultIdleSeconds(mode);
        if (timeout is < 1 or > 3600) throw new ArgumentOutOfRangeException(nameof(idleSeconds));
        stopReason = "Running";
        Marshal.ThrowExceptionForHR(CoInitializeEx(0, 2)); initialized = true;
        dispatchTable = Table((Query)QueryInterface, (RefCount)AddRef, (RefCount)Release, (TypeCount)GetTypeInfoCount, (TypeInfo)GetTypeInfo, (Names)GetNames, (InvokeCall)Invoke);
        factory = Object(Table((Query)QueryInterface, (RefCount)AddRef, (RefCount)Release, (Create)CreateInstance, (Lock)LockServer), true);
        var clsid = new Guid(RegistrationService.Clsid(excel));
        Marshal.ThrowExceptionForHR(CoRegisterClassObject(ref clsid, factory, 4, 1, out cookie));
        var threadId = GetCurrentThreadId();
        idleSince = Environment.TickCount64;
        var heartbeatSince = idleSince;
        log.Write("COM.Activation", new { clsid, apartment = "STA", diagnosticOnly = exporter is null, elevated, mode = mode.ToString(), idleTimeoutSeconds = timeout, userSid = Elevation.CurrentSid(), executable = Environment.ProcessPath, threadId, reportedVersion, versionOverride = diagnosticExcelVersion is not null, textRefreshEnabled = exporter is not null, consoleAttached = NativeConsole.IsAttached });
        Console.WriteLine($"COM-Server bereit: {clsid}. Beendet sich nach {timeout}s ohne aktive Objekte. " + (exporter is null ? "Diagnosemodus ohne Export; Refresh wird aufgezeichnet und abgelehnt." : "EMS-TEXT-Refresh nach XLSX aktiviert; Calc im Benutzerkontext. Version: " + reportedVersion));
        if (diagnosticExcelVersion is not null) Console.WriteLine("Diagnose-Versionsvorgabe: " + reportedVersion + ". Nur zum Erfassen weiterer EMS-Aufrufe; keine Excel-Kompatibilitätsfreigabe.");
        if (mode == ComHostMode.ElevatedDiagnostics) Console.WriteLine($"Explizites Administrator-Diagnoseprofil (Token erhöht: {elevated}): COM-Aufzeichnung, kein Tabellenexport und kein Calc-Start.");
        var timer = SetTimer(0, 0, 500, 0);
        if (timer == 0) throw new System.ComponentModel.Win32Exception();
        ConsoleCancelEventHandler cancel = (_, eventArgs) =>
        {
            Volatile.Write(ref stopReason, "ConsoleCancel");
            if (PostThreadMessage(threadId, 0x0012, 0, 0)) eventArgs.Cancel = true;
        };
        var interactive = !Console.IsInputRedirected;
        if (interactive) Console.CancelKeyPress += cancel;
        try
        {
            while (true)
            {
                var status = GetMessage(out var msg, 0, 0, 0);
                if (status == -1) throw new System.ComponentModel.Win32Exception();
                if (status == 0) { if (Volatile.Read(ref stopReason) == "Running") stopReason = "MessageLoopQuit"; break; }
                TranslateMessage(ref msg); DispatchMessage(ref msg);
                var active = locks > 0 || instances.Values.Any(i => !i.Factory && (i.References > 0 || i.Progress?.HasVisibleError == true));
                var now = Environment.TickCount64;
                if (active) idleSince = now;
                if (!active && now - idleSince >= timeout * 1000L)
                {
                    // Stop new activations before the final lifetime check.
                    Marshal.ThrowExceptionForHR(CoSuspendClassObjects());
                    if (locks == 0 && !instances.Values.Any(i => !i.Factory && (i.References > 0 || i.Progress?.HasVisibleError == true))) { stopReason = "IdleTimeout"; break; }
                    Marshal.ThrowExceptionForHR(CoResumeClassObjects());
                }
                if (mode != ComHostMode.Activation && now - heartbeatSince >= 30000)
                {
                    log.Write("COM.Heartbeat", new { active, createRequests, nameRequests, invokeRequests, typeInfoRequests, idleSeconds = (now - idleSince) / 1000 });
                    heartbeatSince = now;
                }
            }
        }
        catch { stopReason = "HostError"; throw; }
        finally
        {
            if (interactive) Console.CancelKeyPress -= cancel;
            KillTimer(0, timer);
            log.Write("COM.Stopping", new { reason = Volatile.Read(ref stopReason), createRequests, nameRequests, invokeRequests, typeInfoRequests });
        }
    }
    public void Dispose()
    {
        foreach (var instance in instances.Values) instance.Progress?.Dispose();
        if (cookie != 0) { CoRevokeClassObject(cookie); cookie = 0; }
        if (initialized) { CoUninitialize(); initialized = false; }
        if (!shutdownLogged) { log.Write("COM.Shutdown", new { reason = Volatile.Read(ref stopReason), createRequests, nameRequests, invokeRequests, typeInfoRequests }); shutdownLogged = true; }
        foreach (var pointer in allocations) Marshal.FreeHGlobal(pointer);
        allocations.Clear(); GC.KeepAlive(callbacks);
    }
    public static void Probe(bool excel, string? expectedVersion = null)
    {
        var clsid = new Guid(RegistrationService.Clsid(excel)); var iid = DispatchId;
        Marshal.ThrowExceptionForHR(CoInitializeEx(0, 2));
        nint obj = 0;
        try
        {
            Marshal.ThrowExceptionForHR(CoCreateInstance(ref clsid, 0, 4, ref iid, out obj));
            var table = Marshal.ReadIntPtr(obj);
            var count = Marshal.GetDelegateForFunctionPointer<TypeCount>(Marshal.ReadIntPtr(table, 3 * IntPtr.Size));
            Marshal.ThrowExceptionForHR(count(obj, out var typeCount));
            Console.WriteLine($"32-Bit-COM-Aktivierung erfolgreich. Typinformationen: {typeCount}.");
            var names = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(table, 5 * IntPtr.Size));
            var name = Marshal.StringToHGlobalUni("__o365ComWrapper_unsupported_probe__");
            var array = Marshal.AllocHGlobal(IntPtr.Size); var ids = Marshal.AllocHGlobal(4);
            try
            {
                Marshal.WriteIntPtr(array, name); var empty = Guid.Empty;
                var hr = names(obj, ref empty, array, 1, 0, ids);
                if (hr != UnknownName) throw new IOException($"Unerwartetes GetIDsOfNames-HRESULT: 0x{hr:X8}");
                var invoke = Marshal.GetDelegateForFunctionPointer<InvokeCall>(Marshal.ReadIntPtr(table, 6 * IntPtr.Size));
                ProbeApplication(obj, names, invoke);
                ProbeVersion(obj, names, invoke, expectedVersion ?? (excel ? "16.0" : ProductInfo.Version));
                ProbeVisible(obj, names, invoke);
                ProbeWorkbooksAndQuit(clsid);
                var args = new Parameters();
                hr = invoke(obj, 987654, ref empty, 0, 1, ref args, 0, 0, 0);
                if (hr != MemberNotFound) throw new IOException($"Unerwartetes Invoke-HRESULT: 0x{hr:X8}");
                var variantSize = IntPtr.Size == 8 ? 24 : 16;
                var variants = Marshal.AllocHGlobal(variantSize * 4);
                var named = Marshal.AllocHGlobal(4);
                for (var i = 0; i < variantSize * 4; i++) Marshal.WriteByte(variants, i, 0);
                try
                {
                    Marshal.GetNativeVariantForObject("diagnostic marker", variants);
                    Marshal.GetNativeVariantForObject(new object[] { "array marker", 42 }, variants + variantSize);
                    Marshal.WriteInt16(variants, variantSize * 2, 10); // VT_ERROR: omitted optional parameter
                    Marshal.WriteInt32(variants, variantSize * 2 + 8, unchecked((int)0x80020004));
                    Marshal.WriteInt32(named, -3); // DISPID_PROPERTYPUT, named argument first in COM order
                    args = new Parameters { Arguments = variants, Count = 4, NamedIds = named, NamedCount = 1 };
                    hr = invoke(obj, 987655, ref empty, 1031, 4, ref args, 0, 0, 0);
                    if (hr != MemberNotFound) throw new IOException($"Unerwartetes typisiertes Invoke-HRESULT: 0x{hr:X8}");
                }
                finally
                {
                    for (var i = 0; i < 4; i++) VariantClear(variants + i * variantSize);
                    Marshal.FreeHGlobal(variants); Marshal.FreeHGlobal(named);
                }
                var query = Marshal.GetDelegateForFunctionPointer<Query>(Marshal.ReadIntPtr(table));
                var unsupported = new Guid("7E845CED-800D-44E5-BC98-8BD6B420CBF1");
                hr = query(obj, ref unsupported, out var rejected);
                if (hr != NoInterface || rejected != 0) throw new IOException("Unbekannte Schnittstelle wurde nicht korrekt abgelehnt.");
                var info = Marshal.GetDelegateForFunctionPointer<TypeInfo>(Marshal.ReadIntPtr(table, 4 * IntPtr.Size));
                hr = info(obj, 0, 1031, out var typeInfo);
                if (hr != unchecked((int)0x8002000B) || typeInfo != 0) throw new IOException("Unerwartete Typinformationsantwort.");
                Console.WriteLine("IDispatch über Prozessgrenze geprüft: unbekannte Namen und DISPIDs liefern COM-Fehler.");
            }
            finally { Marshal.FreeHGlobal(name); Marshal.FreeHGlobal(array); Marshal.FreeHGlobal(ids); }
        }
        finally
        {
            if (obj != 0) Marshal.GetDelegateForFunctionPointer<RefCount>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), 2 * IntPtr.Size))(obj);
            CoUninitialize();
        }
    }
    private static void ProbeApplication(nint obj, Names names, InvokeCall invoke)
    {
        var empty = Guid.Empty;
        var name = Marshal.StringToHGlobalUni("aPpLiCaTiOn");
        var nameArray = Marshal.AllocHGlobal(IntPtr.Size * 2);
        var ids = Marshal.AllocHGlobal(8);
        var result = Marshal.AllocHGlobal(IntPtr.Size == 8 ? 24 : 16);
        var variantSize = IntPtr.Size == 8 ? 24 : 16;
        for (var i = 0; i < variantSize; i++) Marshal.WriteByte(result, i, 0);
        try
        {
            Marshal.WriteIntPtr(nameArray, name);
            Marshal.ThrowExceptionForHR(names(obj, ref empty, nameArray, 1, 1031, ids));
            var id = Marshal.ReadInt32(ids);
            if (id != ApplicationId) throw new IOException("Application-DISPID fehlt.");
            var args = new Parameters();
            foreach (ushort flags in new ushort[] { 2, 3 })
            {
                Marshal.ThrowExceptionForHR(invoke(obj, id, ref empty, 1031, flags, ref args, result, 0, 0));
                if (Marshal.ReadInt16(result) != 9 || Marshal.ReadIntPtr(result, 8) == 0)
                    throw new IOException("Application liefert kein IDispatch.");
                var application = Marshal.ReadIntPtr(result, 8);
                var query = Marshal.GetDelegateForFunctionPointer<Query>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(application)));
                var unknown = UnknownId;
                Marshal.ThrowExceptionForHR(query(application, ref unknown, out var identity));
                var originalQuery = Marshal.GetDelegateForFunctionPointer<Query>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj)));
                Marshal.ThrowExceptionForHR(originalQuery(obj, ref unknown, out var originalIdentity));
                try { if (identity != originalIdentity) throw new IOException("Application verändert die COM-Identität."); }
                finally
                {
                    Marshal.Release(identity); Marshal.Release(originalIdentity);
                }
                var childNames = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(application), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(childNames(application, ref empty, nameArray, 1, 1031, ids));
                Marshal.ThrowExceptionForHR(VariantClear(result));
            }
            // Read-only: supply valid PROPERTYPUT DISPPARAMS so rejection comes from the server.
            foreach (ushort flags in new ushort[] { 1, 4, 8 })
            {
                Marshal.WriteInt32(ids, -3);
                args = flags == 1 ? new Parameters() : new Parameters { Arguments = result, Count = 1, NamedIds = ids, NamedCount = 1 };
                var rejected = invoke(obj, id, ref empty, 0, flags, ref args, result, 0, 0);
                if (rejected != MemberNotFound)
                    throw new IOException($"Application-Zugriff {flags}: 0x{rejected:X8}.");
                VariantClear(result);
            }
            args = new Parameters();
            Marshal.ThrowExceptionForHR(invoke(obj, id, ref empty, 0, 2, ref args, 0, 0, 0));
            args = new Parameters { Arguments = result, Count = 1 };
            if (invoke(obj, id, ref empty, 0, 2, ref args, 0, 0, 0) != unchecked((int)0x8002000E))
                throw new IOException("Application akzeptiert Argumente.");
            Marshal.WriteIntPtr(nameArray, IntPtr.Size, name);
            if (names(obj, ref empty, nameArray, 2, 0, ids) != UnknownName || Marshal.ReadInt32(ids, 4) != -1)
                throw new IOException("Application akzeptiert unbekannte Parameternamen.");
            Console.WriteLine("Application über Prozessgrenze geprüft: VT_DISPATCH, gleiche COM-Identität, schreibgeschützt.");
        }
        finally
        {
            VariantClear(result); Marshal.FreeHGlobal(result); Marshal.FreeHGlobal(ids);
            Marshal.FreeHGlobal(nameArray); Marshal.FreeHGlobal(name);
        }
    }
    private static void ProbeVersion(nint obj, Names names, InvokeCall invoke, string expectedVersion)
    {
        var empty = Guid.Empty;
        var name = Marshal.StringToHGlobalUni("vErSiOn");
        var namesArray = Marshal.AllocHGlobal(IntPtr.Size);
        var ids = Marshal.AllocHGlobal(4);
        var result = Marshal.AllocHGlobal(IntPtr.Size == 8 ? 24 : 16);
        for (var i = 0; i < (IntPtr.Size == 8 ? 24 : 16); i++) Marshal.WriteByte(result, i, 0);
        try
        {
            Marshal.WriteIntPtr(namesArray, name);
            foreach (uint locale in new uint[] { 2048, 0, 9 })
            {
                Marshal.ThrowExceptionForHR(names(obj, ref empty, namesArray, 1, locale, ids));
                if (Marshal.ReadInt32(ids) != VersionId) throw new IOException("Version-DISPID fehlt.");
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    var args = new Parameters();
                    Marshal.ThrowExceptionForHR(invoke(obj, VersionId, ref empty, locale, flags, ref args, result, 0, 0));
                    if (Marshal.ReadInt16(result) != 8 || Marshal.PtrToStringBSTR(Marshal.ReadIntPtr(result, 8)) != expectedVersion)
                        throw new IOException("Version liefert nicht die erwartete Zeichenfolge als BSTR.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            Marshal.WriteInt32(ids, -3);
            foreach (ushort flags in new ushort[] { 4, 8 })
            {
                var args = new Parameters { Arguments = result, Count = 1, NamedIds = ids, NamedCount = 1 };
                if (invoke(obj, VersionId, ref empty, 0, flags, ref args, 0, 0, 0) != MemberNotFound)
                    throw new IOException("Version akzeptiert Schreibzugriffe.");
            }
            var withArgument = new Parameters { Arguments = result, Count = 1 };
            if (invoke(obj, VersionId, ref empty, 0, 2, ref withArgument, 0, 0, 0) != unchecked((int)0x8002000E))
                throw new IOException("Version akzeptiert Argumente.");
            Console.WriteLine("Version: VT_BSTR, wrapper=" + ProductInfo.Version + ", reported=" + expectedVersion + ", read-only; LCID 2048/0/9 verified.");
        }
        finally
        {
            VariantClear(result); Marshal.FreeHGlobal(result); Marshal.FreeHGlobal(ids);
            Marshal.FreeHGlobal(namesArray); Marshal.FreeHGlobal(name);
        }
    }
    private static void ProbeVisible(nint obj, Names names, InvokeCall invoke)
    {
        var empty = Guid.Empty;
        var name = Marshal.StringToHGlobalUni("vIsIbLe");
        var namesArray = Marshal.AllocHGlobal(IntPtr.Size);
        var namedId = Marshal.AllocHGlobal(4);
        var error = Marshal.AllocHGlobal(4);
        var size = IntPtr.Size == 8 ? 24 : 16;
        var result = Marshal.AllocHGlobal(size);
        var value = Marshal.AllocHGlobal(size);
        for (var i = 0; i < size; i++) { Marshal.WriteByte(result, i, 0); Marshal.WriteByte(value, i, 0); }
        try
        {
            Marshal.WriteIntPtr(namesArray, name);
            Marshal.ThrowExceptionForHR(names(obj, ref empty, namesArray, 1, 2048, namedId));
            if (Marshal.ReadInt32(namedId) != VisibleId) throw new IOException("Visible-DISPID fehlt.");
            void Read(bool expected)
            {
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    var args = new Parameters();
                    Marshal.ThrowExceptionForHR(invoke(obj, VisibleId, ref empty, 2048, flags, ref args, result, 0, 0));
                    if (Marshal.ReadInt16(result) != 11 || Marshal.ReadInt16(result, 8) != (expected ? -1 : 0))
                        throw new IOException("Visible liefert nicht den erwarteten VT_BOOL.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            Read(false);
            Marshal.WriteInt32(namedId, -3);
            Marshal.WriteInt16(value, 11);
            foreach (short boolean in new short[] { -1, 0, -1 })
            {
                Marshal.WriteInt16(value, 8, boolean);
                var args = new Parameters { Arguments = value, Count = 1, NamedIds = namedId, NamedCount = 1 };
                Marshal.ThrowExceptionForHR(invoke(obj, VisibleId, ref empty, 2048, 4, ref args, result, 0, error));
                Read(boolean != 0);
            }
            var badType = new Parameters { Arguments = value, Count = 1, NamedIds = namedId, NamedCount = 1 };
            Marshal.WriteInt16(value, 3); // VT_I4 is not silently treated as a Boolean.
            Marshal.WriteInt32(value, 8, 42);
            Marshal.WriteInt32(error, -1);
            if (invoke(obj, VisibleId, ref empty, 0, 4, ref badType, 0, 0, error) != unchecked((int)0x80020005) || Marshal.ReadInt32(error) != 0)
                throw new IOException("Visible akzeptiert einen falschen Typ oder liefert keinen Argumentindex.");
            Read(true);
            var wrongCount = new Parameters { Arguments = value, Count = 1 };
            if (invoke(obj, VisibleId, ref empty, 0, 2, ref wrongCount, 0, 0, 0) != unchecked((int)0x8002000E))
                throw new IOException("Visible akzeptiert Getter-Argumente.");
            if (invoke(obj, VisibleId, ref empty, 0, 4, ref wrongCount, 0, 0, 0) != unchecked((int)0x80020004))
                throw new IOException("Visible akzeptiert fehlendes DISPID_PROPERTYPUT.");
            if (invoke(obj, VisibleId, ref empty, 0, 8, ref badType, 0, 0, 0) != MemberNotFound)
                throw new IOException("Visible akzeptiert PROPERTYPUTREF.");
            Marshal.WriteInt16(value, 11); Marshal.WriteInt16(value, 8, 0);
            Marshal.ThrowExceptionForHR(invoke(obj, VisibleId, ref empty, 0, 4, ref badType, 0, 0, 0));
            Read(false);
            Console.WriteLine("Visible: VT_BOOL get/put, true/false state and argument errors verified.");
        }
        finally
        {
            VariantClear(result); VariantClear(value); Marshal.FreeHGlobal(result); Marshal.FreeHGlobal(value);
            Marshal.FreeHGlobal(namesArray); Marshal.FreeHGlobal(namedId); Marshal.FreeHGlobal(error); Marshal.FreeHGlobal(name);
        }
    }
    private static void ProbeWorkbooksAndQuit(Guid clsid)
    {
        var iid = DispatchId; var empty = Guid.Empty;
        nint app = 0, collection = 0, returnedApp = 0, workbook = 0, activeSheet = 0, range = 0, queryTables = 0, queryTable = 0;
        var size = IntPtr.Size == 8 ? 24 : 16;
        var result = Marshal.AllocHGlobal(size);
        var argument = Marshal.AllocHGlobal(size * 3);
        var nameArray = Marshal.AllocHGlobal(IntPtr.Size * 4);
        var ids = Marshal.AllocHGlobal(16);
        for (var i = 0; i < size; i++) Marshal.WriteByte(result, i, 0);
        for (var i = 0; i < size * 3; i++) Marshal.WriteByte(argument, i, 0);
        int Resolve(nint target, string name)
        {
            var text = Marshal.StringToHGlobalUni(name);
            try
            {
                Marshal.WriteIntPtr(nameArray, text);
                var names = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(names(target, ref empty, nameArray, 1, 2048, ids));
                return Marshal.ReadInt32(ids);
            }
            finally { Marshal.FreeHGlobal(text); }
        }
        int Call(nint target, int id, ushort flags, ref Parameters args, nint output = 0, nint argumentError = 0)
        {
            var invoke = Marshal.GetDelegateForFunctionPointer<InvokeCall>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(target), 6 * IntPtr.Size));
            return invoke(target, id, ref empty, 2048, flags, ref args, output, 0, argumentError);
        }
        nint TakeDispatch()
        {
            if (Marshal.ReadInt16(result) != 9 || Marshal.ReadIntPtr(result, 8) == 0) throw new IOException("Workbooks/Application liefert kein IDispatch.");
            var pointer = Marshal.ReadIntPtr(result, 8);
            Marshal.WriteInt16(result, 0); // Transfer the owned VARIANT reference to this probe.
            return pointer;
        }
        try
        {
            Marshal.ThrowExceptionForHR(CoCreateInstance(ref clsid, 0, 4, ref iid, out app));
            var args = new Parameters();
            var rangeId = Resolve(app, "rAnGe");
            Marshal.GetNativeVariantForObject("A1", argument);
            var beforeAdd = new Parameters { Arguments = argument, Count = 1 };
            if (Call(app, rangeId, 3, ref beforeAdd) != unchecked((int)0x800A03EC)) throw new IOException("Range funktioniert ohne aktives Blatt.");
            VariantClear(argument);
            var activeSheetId = Resolve(app, "aCtIvEsHeEt");
            Marshal.ThrowExceptionForHR(Call(app, activeSheetId, 3, ref args, result));
            if (Marshal.ReadInt16(result) != 9 || Marshal.ReadIntPtr(result, 8) != 0) throw new IOException("ActiveSheet ist ohne Workbook nicht Nothing.");
            Marshal.ThrowExceptionForHR(VariantClear(result));
            var workbooks = Resolve(app, "wOrKbOoKs");
            if (workbooks != WorkbooksId) throw new IOException("Workbooks-DISPID fehlt.");
            Marshal.ThrowExceptionForHR(Call(app, workbooks, 3, ref args, result)); collection = TakeDispatch();
            if (collection == app) throw new IOException("Workbooks ist kein eigenes Objekt.");
            // Repeated access must identify the same collection while it is alive.
            Marshal.ThrowExceptionForHR(Call(app, workbooks, 2, ref args, result));
            var second = TakeDispatch();
            nint firstIdentity = 0, secondIdentity = 0;
            try
            {
                var unknown = UnknownId;
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(collection, in unknown, out firstIdentity));
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(second, in unknown, out secondIdentity));
                if (firstIdentity != secondIdentity) throw new IOException("Workbooks-Identität verändert sich.");
            }
            finally
            {
                if (firstIdentity != 0) Marshal.Release(firstIdentity);
                if (secondIdentity != 0) Marshal.Release(secondIdentity);
                Marshal.Release(second);
            }
            var add = Resolve(collection, "aDd");
            var addName = Marshal.StringToHGlobalUni("Add");
            var templateName = Marshal.StringToHGlobalUni("tEmPlAtE");
            try
            {
                Marshal.WriteIntPtr(nameArray, addName); Marshal.WriteIntPtr(nameArray, IntPtr.Size, templateName);
                var names = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(collection), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(names(collection, ref empty, nameArray, 2, 2048, ids));
                if (Marshal.ReadInt32(ids) != AddId || Marshal.ReadInt32(ids, 4) != 0) throw new IOException("Add.Template-Namensauflösung fehlt.");
            }
            finally { Marshal.FreeHGlobal(addName); Marshal.FreeHGlobal(templateName); }
            foreach (var templateType in new[] { -1, 0, 10, 8, 2, 3 })
            {
                VariantClear(argument);
                if (templateType == 8) Marshal.GetNativeVariantForObject(@"C:\not-present\EMS\Übernahme.html", argument);
                else if (templateType >= 0)
                {
                    Marshal.WriteInt16(argument, (short)templateType);
                    if (templateType == 10) Marshal.WriteInt32(argument, 8, unchecked((int)0x80020004));
                    if (templateType is 2 or 3) Marshal.WriteInt32(argument, 8, -4167);
                }
                Marshal.WriteInt32(ids, 0); // Template parameter
                var addArgs = templateType == -1 ? new Parameters() : new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
                Marshal.ThrowExceptionForHR(Call(collection, add, 1, ref addArgs, result));
                var created = TakeDispatch();
                if (created == collection || created == app || created == workbook) throw new IOException("Add liefert kein neues Workbook-Objekt.");
                if (workbook != 0) Marshal.Release(workbook);
                workbook = created;
                Marshal.ThrowExceptionForHR(Call(app, activeSheetId, 2, ref args, result));
                var sheet = TakeDispatch();
                if (sheet == workbook || sheet == collection || sheet == app || sheet == activeSheet) throw new IOException("ActiveSheet folgt nicht der neuen Arbeitsmappe.");
                if (activeSheet != 0) Marshal.Release(activeSheet);
                activeSheet = sheet;
            }
            var protectContents = Resolve(activeSheet, "pRoTeCtCoNtEnTs");
            if (protectContents != ProtectContentsId) throw new IOException("ProtectContents-DISPID fehlt.");
            foreach (ushort flags in new ushort[] { 2, 3 })
            {
                Marshal.ThrowExceptionForHR(Call(activeSheet, protectContents, flags, ref args, result));
                if (Marshal.ReadInt16(result) != 11 || Marshal.ReadInt16(result, 8) != 0) throw new IOException("ProtectContents liefert nicht VT_BOOL/False.");
                Marshal.ThrowExceptionForHR(VariantClear(result));
            }
            VariantClear(argument); Marshal.WriteInt16(argument, 11); Marshal.WriteInt16(argument, 8, -1);
            Marshal.WriteInt32(ids, -3);
            var protectWrite = new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
            foreach (ushort flags in new ushort[] { 4, 8 })
                if (Call(activeSheet, protectContents, flags, ref protectWrite) != MemberNotFound) throw new IOException("ProtectContents akzeptiert Schreibzugriffe.");
            if (Call(activeSheet, protectContents, 2, ref protectWrite) != unchecked((int)0x8002000E)) throw new IOException("ProtectContents akzeptiert Argumente.");
            if (Call(activeSheet, protectContents, 1, ref args) != MemberNotFound) throw new IOException("ProtectContents akzeptiert Methodenaufruf.");
            foreach (var other in new[] { app, collection, workbook })
                if (Call(other, protectContents, 2, ref args) != MemberNotFound) throw new IOException("ProtectContents ist außerhalb Worksheet verfügbar.");
            Console.WriteLine("ProtectContents: VT_BOOL false, read-only Worksheet property and argument errors verified.");
            Marshal.Release(activeSheet); activeSheet = 0;
            VariantClear(argument); Marshal.WriteInt16(argument, 11); // Invalid Boolean template
            var badTemplate = new Parameters { Arguments = argument, Count = 1 };
            if (Call(collection, add, 1, ref badTemplate) != unchecked((int)0x80020005)) throw new IOException("Add akzeptiert Boolean-Template.");
            Marshal.WriteInt16(argument, 10); Marshal.WriteInt32(argument, 8, unchecked((int)0x80004005));
            if (Call(collection, add, 1, ref badTemplate) != unchecked((int)0x80020005)) throw new IOException("Add akzeptiert beliebige Fehlerwerte.");
            var tooMany = new Parameters { Arguments = argument, Count = 2 };
            if (Call(collection, add, 1, ref tooMany) != unchecked((int)0x8002000E)) throw new IOException("Add akzeptiert zu viele Argumente.");
            Marshal.WriteInt32(ids, 42);
            var unknownParameter = new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
            if (Call(collection, add, 1, ref unknownParameter) != unchecked((int)0x80020004)) throw new IOException("Add akzeptiert unbekannte Parameternummer.");
            if (Call(collection, add, 2, ref args) != MemberNotFound) throw new IOException("Add akzeptiert PROPERTYGET.");
            if (Call(workbook, add, 1, ref args) != MemberNotFound) throw new IOException("Workbook akzeptiert Workbooks.Add.");
            Marshal.Release(app); app = 0; // Child must keep the application alive.
            Marshal.ThrowExceptionForHR(Call(collection, Resolve(collection, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, Resolve(returnedApp, "Version"), 2, ref args, result));
            if (Marshal.ReadInt16(result) != 8) throw new IOException("Workbooks verliert seine Application.");
            Marshal.ThrowExceptionForHR(VariantClear(result));
            if (Call(collection, VersionId, 2, ref args, result) != MemberNotFound) throw new IOException("Workbooks akzeptiert Application-Member.");
            Marshal.Release(collection); collection = 0;
            Marshal.Release(returnedApp); returnedApp = 0; // Workbook alone must keep Application alive.
            Marshal.ThrowExceptionForHR(Call(workbook, Resolve(workbook, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, workbooks, 3, ref args, result)); collection = TakeDispatch();
            Console.WriteLine("Workbooks.Add: distinct Workbook, optional templates, argument errors and parent lifetime verified; no file imported.");
            Marshal.ThrowExceptionForHR(Call(returnedApp, activeSheetId, 3, ref args, result)); activeSheet = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, activeSheetId, 2, ref args, result));
            var repeatedSheet = TakeDispatch();
            try { if (repeatedSheet != activeSheet) throw new IOException("ActiveSheet-Identität verändert sich ohne Add."); }
            finally { Marshal.Release(repeatedSheet); }
            var wrongSheetArgs = new Parameters { Arguments = argument, Count = 1 };
            if (Call(returnedApp, activeSheetId, 2, ref wrongSheetArgs) != unchecked((int)0x8002000E)) throw new IOException("ActiveSheet akzeptiert Argumente.");
            if (Call(returnedApp, activeSheetId, 1, ref args) != MemberNotFound) throw new IOException("ActiveSheet akzeptiert Methodenaufruf.");
            if (Call(activeSheet, AddId, 1, ref args) != MemberNotFound) throw new IOException("Worksheet akzeptiert Workbooks.Add.");
            Marshal.Release(workbook); workbook = 0;
            Marshal.Release(collection); collection = 0;
            Marshal.Release(returnedApp); returnedApp = 0;
            // Only Worksheet is held: it must pin Workbook, which in turn pins Application.
            Marshal.ThrowExceptionForHR(Call(activeSheet, Resolve(activeSheet, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, workbooks, 3, ref args, result)); collection = TakeDispatch();
            Console.WriteLine("ActiveSheet: Nothing before Add, stable Worksheet per Workbook, active switching and child lifetime verified.");
            void KeepRange(ref Parameters rangeArgs)
            {
                Marshal.ThrowExceptionForHR(Call(returnedApp, rangeId, 3, ref rangeArgs, result));
                var created = TakeDispatch();
                if (created == activeSheet || created == collection || created == returnedApp) throw new IOException("Range ist kein eigenes Objekt.");
                if (range != 0) Marshal.Release(range);
                range = created;
            }
            VariantClear(argument); VariantClear(argument + size);
            Marshal.GetNativeVariantForObject("$b$2:$d$4", argument);
            var oneCell = new Parameters { Arguments = argument, Count = 1 }; KeepRange(ref oneCell);
            VariantClear(argument); Marshal.GetNativeVariantForObject("D4", argument);
            Marshal.GetNativeVariantForObject("B2", argument + size); // Reverse COM order: Cell2, Cell1.
            var twoCells = new Parameters { Arguments = argument, Count = 2 }; KeepRange(ref twoCells);
            Marshal.WriteInt32(ids, 1); Marshal.WriteInt32(ids, 4, 0);
            var namedCells = new Parameters { Arguments = argument, Count = 2, NamedIds = ids, NamedCount = 2 }; KeepRange(ref namedCells);
            var mixedCells = new Parameters { Arguments = argument, Count = 2, NamedIds = ids, NamedCount = 1 }; KeepRange(ref mixedCells);
            VariantClear(argument); Marshal.WriteInt16(argument, 10); Marshal.WriteInt32(argument, 8, unchecked((int)0x80020004));
            KeepRange(ref twoCells); // Omitted Cell2, B2 remains Cell1.
            if (Call(returnedApp, rangeId, 3, ref args) != unchecked((int)0x8002000E)) throw new IOException("Range akzeptiert fehlendes Cell1.");
            var onlyCell2 = new Parameters { Arguments = argument + size, Count = 1, NamedIds = ids, NamedCount = 1 };
            if (Call(returnedApp, rangeId, 3, ref onlyCell2) != unchecked((int)0x8002000F)) throw new IOException("Range akzeptiert nur Cell2.");
            VariantClear(argument); Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            Marshal.WriteInt32(ids, -1);
            if (Call(returnedApp, rangeId, 3, ref oneCell, argumentError: ids) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids) != 0) throw new IOException("Range liefert keinen Typfehler mit Argumentindex.");
            VariantClear(argument); Marshal.GetNativeVariantForObject("XFE1", argument);
            if (Call(returnedApp, rangeId, 3, ref oneCell) != unchecked((int)0x80070057)) throw new IOException("Range akzeptiert ungültige Blattadresse.");
            if (Call(returnedApp, rangeId, 1, ref oneCell) != MemberNotFound) throw new IOException("Range akzeptiert reinen Methodenaufruf.");
            if (Call(activeSheet, rangeId, 3, ref oneCell) != MemberNotFound) throw new IOException("Nicht implementiertes Worksheet.Range wurde akzeptiert.");
            if (Call(range, AddId, 1, ref args) != MemberNotFound) throw new IOException("Range akzeptiert Workbooks.Add.");
            var select = Resolve(range, "sElEcT");
            if (select != SelectId) throw new IOException("Select-DISPID fehlt.");
            foreach (ushort flags in new ushort[] { 1, 3 })
            {
                Marshal.ThrowExceptionForHR(Call(range, select, flags, ref args, result));
                if (Marshal.ReadInt16(result) != 0) throw new IOException("Diagnose-Select liefert nicht VT_EMPTY.");
            }
            if (Call(range, select, 2, ref args) != MemberNotFound) throw new IOException("Select akzeptiert PROPERTYGET.");
            if (Call(range, select, 1, ref oneCell) != unchecked((int)0x8002000E)) throw new IOException("Select akzeptiert Argumente.");
            if (Call(returnedApp, select, 1, ref args) != MemberNotFound || Call(activeSheet, select, 1, ref args) != MemberNotFound)
                throw new IOException("Range.Select wird auf fremden Objekten angeboten.");
            Marshal.ThrowExceptionForHR(Call(collection, AddId, 1, ref args)); // Changes the active workbook.
            if (Call(range, select, 1, ref args) != unchecked((int)0x800A03EC)) throw new IOException("Range.Select ignoriert ein inzwischen anderes aktives Blatt.");
            Console.WriteLine("Range.Select: diagnostic selection, empty result, argument errors and inactive sheet rejection verified.");
            Marshal.Release(activeSheet); activeSheet = 0;
            Marshal.Release(collection); collection = 0;
            Marshal.Release(returnedApp); returnedApp = 0;
            // Only Range remains: Range -> Worksheet -> Workbook -> Application must stay alive.
            Marshal.ThrowExceptionForHR(Call(range, Resolve(range, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, activeSheetId, 3, ref args, result)); activeSheet = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, workbooks, 3, ref args, result)); collection = TakeDispatch();
            Console.WriteLine("Range: A1 validation, reversed/named/mixed/optional arguments and child lifetime verified; no cell data accessed.");
            var queryTablesId = Resolve(activeSheet, "qUeRyTaBlEs");
            if (queryTablesId != QueryTablesId) throw new IOException("QueryTables-DISPID fehlt.");
            Marshal.ThrowExceptionForHR(Call(activeSheet, queryTablesId, 3, ref args, result)); queryTables = TakeDispatch();
            if (queryTables == activeSheet || queryTables == collection || queryTables == returnedApp) throw new IOException("QueryTables ist kein eigenes Objekt.");
            Marshal.ThrowExceptionForHR(Call(activeSheet, queryTablesId, 2, ref args, result));
            var repeatedQueries = TakeDispatch();
            try { if (repeatedQueries != queryTables) throw new IOException("QueryTables-Identität verändert sich."); }
            finally { Marshal.Release(repeatedQueries); }
            if (Call(activeSheet, queryTablesId, 3, ref oneCell) != unchecked((int)0x8002000E)) throw new IOException("QueryTables akzeptiert Argumente.");
            if (Call(activeSheet, queryTablesId, 1, ref args) != MemberNotFound) throw new IOException("QueryTables akzeptiert Methodenaufruf.");
            Marshal.WriteInt32(ids, -3);
            var queryWrite = new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
            if (Call(activeSheet, queryTablesId, 4, ref queryWrite) != MemberNotFound) throw new IOException("QueryTables akzeptiert Schreibzugriffe.");
            if (Call(returnedApp, queryTablesId, 3, ref args) != MemberNotFound || Call(range, queryTablesId, 3, ref args) != MemberNotFound)
                throw new IOException("QueryTables ist außerhalb Worksheet verfügbar.");
            if (Call(queryTables, AddId, 1, ref args) != unchecked((int)0x8002000E)) throw new IOException("QueryTables.Add akzeptiert fehlende Pflichtargumente.");
            var supportedAddName = Marshal.StringToHGlobalUni("Add");
            try
            {
                Marshal.WriteIntPtr(nameArray, supportedAddName);
                var queryNames = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(queryTables), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(queryNames(queryTables, ref empty, nameArray, 1, 2048, ids));
                if (Marshal.ReadInt32(ids) != AddId) throw new IOException("QueryTables.Add-DISPID fehlt.");
            }
            finally { Marshal.FreeHGlobal(supportedAddName); }
            Marshal.Release(range); range = 0;
            Marshal.Release(activeSheet); activeSheet = 0;
            Marshal.Release(collection); collection = 0;
            Marshal.Release(returnedApp); returnedApp = 0;
            // Only QueryTables remains: it must pin Worksheet, Workbook and Application.
            Marshal.ThrowExceptionForHR(Call(queryTables, Resolve(queryTables, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, activeSheetId, 3, ref args, result)); activeSheet = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, workbooks, 3, ref args, result)); collection = TakeDispatch();
            VariantClear(argument); Marshal.GetNativeVariantForObject("A1", argument);
            Marshal.ThrowExceptionForHR(Call(returnedApp, rangeId, 3, ref oneCell, result)); range = TakeDispatch();
            Console.WriteLine("QueryTables: distinct stable read-only collection, member separation and child lifetime verified; no query executed.");
            var queryParameterNames = new[] { "Add", "cOnNeCtIoN", "dEsTiNaTiOn", "sQl" }.Select(Marshal.StringToHGlobalUni).ToArray();
            try
            {
                for (var i = 0; i < queryParameterNames.Length; i++) Marshal.WriteIntPtr(nameArray, i * IntPtr.Size, queryParameterNames[i]);
                var queryNames = Marshal.GetDelegateForFunctionPointer<Names>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(queryTables), 5 * IntPtr.Size));
                Marshal.ThrowExceptionForHR(queryNames(queryTables, ref empty, nameArray, 4, 2048, ids));
                if (Marshal.ReadInt32(ids) != AddId || Marshal.ReadInt32(ids, 4) != 0 || Marshal.ReadInt32(ids, 8) != 1 || Marshal.ReadInt32(ids, 12) != 2)
                    throw new IOException("QueryTables.Add-Parameternamen falsch.");
            }
            finally { foreach (var pointer in queryParameterNames) Marshal.FreeHGlobal(pointer); }
            Parameters QueryArgs(bool named, int sqlType = -1)
            {
                for (var i = 0; i < 3; i++) VariantClear(argument + i * size);
                var count = sqlType < 0 ? 2 : 3;
                var connectionSlot = named ? 0 : count - 1;
                var destinationSlot = named ? 1 : count - 2;
                Marshal.GetNativeVariantForObject(@"TEXT;C:\not-present\EMS\Übernahme.html", argument + connectionSlot * size);
                Marshal.AddRef(range);
                Marshal.WriteInt16(argument + destinationSlot * size, 9); Marshal.WriteIntPtr(argument + destinationSlot * size, 8, range);
                if (sqlType >= 0)
                {
                    var sql = argument + (named ? 2 : 0) * size;
                    if (sqlType == 8) Marshal.GetNativeVariantForObject("diagnostic SQL marker; never executed", sql);
                    else { Marshal.WriteInt16(sql, (short)sqlType); if (sqlType == 10) Marshal.WriteInt32(sql, 8, unchecked((int)0x80020004)); }
                }
                for (var i = 0; i < count; i++) Marshal.WriteInt32(ids, i * 4, i);
                return new Parameters { Arguments = argument, Count = (uint)count, NamedIds = named ? ids : 0, NamedCount = named ? (uint)count : 0 };
            }
            foreach (var shape in new[] { (Named: false, Sql: -1), (Named: true, Sql: -1), (Named: false, Sql: 10), (Named: true, Sql: 0), (Named: true, Sql: 8) })
            {
                var queryArgs = QueryArgs(shape.Named, shape.Sql);
                Marshal.ThrowExceptionForHR(Call(queryTables, AddId, 1, ref queryArgs, result));
                var created = TakeDispatch();
                if (created == queryTables || created == range || created == queryTable) throw new IOException("QueryTables.Add liefert kein eigenes QueryTable-Objekt.");
                if (queryTable != 0) Marshal.Release(queryTable);
                queryTable = created;
            }
            var mixedQuery = QueryArgs(false); Marshal.WriteInt32(ids, 1); mixedQuery.NamedIds = ids; mixedQuery.NamedCount = 1;
            Marshal.ThrowExceptionForHR(Call(queryTables, AddId, 3, ref mixedQuery, result));
            var mixedResult = TakeDispatch(); Marshal.Release(mixedResult);
            Marshal.ThrowExceptionForHR(Call(collection, AddId, 1, ref args)); // Another workbook/worksheet becomes active.
            for (var i = 0; i < 3; i++) VariantClear(argument + i * size);
            Marshal.GetNativeVariantForObject("A1", argument);
            Marshal.ThrowExceptionForHR(Call(returnedApp, rangeId, 3, ref oneCell, result));
            var foreignDestination = TakeDispatch();
            try
            {
                var foreignQuery = QueryArgs(false);
                VariantClear(argument); Marshal.AddRef(foreignDestination);
                Marshal.WriteInt16(argument, 9); Marshal.WriteIntPtr(argument, 8, foreignDestination);
                if (Call(queryTables, AddId, 1, ref foreignQuery) != unchecked((int)0x800A03EC))
                    throw new IOException("QueryTables.Add akzeptiert ein Ziel auf einem anderen Worksheet.");
            }
            finally { Marshal.Release(foreignDestination); }
            var invalidQuery = QueryArgs(false);
            VariantClear(argument + size); Marshal.WriteInt16(argument + size, 11);
            Marshal.WriteInt32(ids, -1);
            if (Call(queryTables, AddId, 1, ref invalidQuery, argumentError: ids) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids) != 1)
                throw new IOException("QueryTables.Add liefert keinen Connection-Typfehler mit COM-Argumentindex.");
            invalidQuery = QueryArgs(false);
            VariantClear(argument); Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTables, AddId, 1, ref invalidQuery) != unchecked((int)0x80020005)) throw new IOException("QueryTables.Add akzeptiert Nicht-Range-Ziel.");
            invalidQuery = QueryArgs(true); Marshal.WriteInt32(ids, 4, 0);
            if (Call(queryTables, AddId, 1, ref invalidQuery) != unchecked((int)0x80020004)) throw new IOException("QueryTables.Add akzeptiert doppelte Parameternamen.");
            if (Call(queryTables, AddId, 2, ref args) != MemberNotFound) throw new IOException("QueryTables.Add akzeptiert PROPERTYGET.");
            if (Call(queryTable, AddId, 1, ref args) != MemberNotFound) throw new IOException("QueryTable akzeptiert Collection.Add.");
            for (var i = 0; i < 3; i++) VariantClear(argument + i * size);
            Marshal.Release(range); range = 0;
            Marshal.Release(queryTables); queryTables = 0;
            Marshal.Release(activeSheet); activeSheet = 0;
            Marshal.Release(collection); collection = 0;
            Marshal.Release(returnedApp); returnedApp = 0;
            // Only QueryTable remains: both collection and destination dependencies must stay alive.
            Marshal.ThrowExceptionForHR(Call(queryTable, Resolve(queryTable, "Application"), 3, ref args, result)); returnedApp = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, activeSheetId, 3, ref args, result)); activeSheet = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(activeSheet, queryTablesId, 3, ref args, result)); queryTables = TakeDispatch();
            Marshal.ThrowExceptionForHR(Call(returnedApp, workbooks, 3, ref args, result)); collection = TakeDispatch();
            Marshal.GetNativeVariantForObject("A1", argument);
            Marshal.ThrowExceptionForHR(Call(returnedApp, rangeId, 3, ref oneCell, result)); range = TakeDispatch();
            Console.WriteLine("QueryTables.Add: Connection/Destination/Sql binding, native Range marshalling, errors and QueryTable lifetime verified; no import.");
            var nameId = Resolve(queryTable, "nAmE");
            if (nameId != NameId) throw new IOException("QueryTable.Name-DISPID fehlt.");
            string ReadQueryName()
            {
                Marshal.ThrowExceptionForHR(Call(queryTable, nameId, 3, ref args, result));
                if (Marshal.ReadInt16(result) != 8) throw new IOException("QueryTable.Name liefert kein BSTR.");
                var name = Marshal.PtrToStringBSTR(Marshal.ReadIntPtr(result, 8));
                Marshal.ThrowExceptionForHR(VariantClear(result));
                return name;
            }
            if (string.IsNullOrWhiteSpace(ReadQueryName())) throw new IOException("QueryTable hat keinen Diagnosenamen.");
            var nameWrite = new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
            foreach (var name in new[] { "DiagQueryName_Ä_001", new string('N', 255) })
            {
                VariantClear(argument); Marshal.GetNativeVariantForObject(name, argument); Marshal.WriteInt32(ids, -3);
                Marshal.ThrowExceptionForHR(Call(queryTable, nameId, 4, ref nameWrite));
                if (ReadQueryName() != name) throw new IOException("QueryTable.Name verliert Unicode oder Länge.");
            }
            foreach (var invalidName in new[] { "", "  ", new string('N', 256), "invalid\0name" })
            {
                VariantClear(argument); Marshal.GetNativeVariantForObject(invalidName, argument); Marshal.WriteInt32(ids, -3);
                if (Call(queryTable, nameId, 4, ref nameWrite) != unchecked((int)0x80070057)) throw new IOException("QueryTable.Name akzeptiert ungültigen Diagnosenamen.");
                if (ReadQueryName() != new string('N', 255)) throw new IOException("Ungültiger Name verändert den Zustand.");
            }
            VariantClear(argument); Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            if (Call(queryTable, nameId, 4, ref nameWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("QueryTable.Name akzeptiert Nicht-BSTR oder liefert keinen Argumentindex.");
            if (Call(queryTable, nameId, 2, ref nameWrite) != unchecked((int)0x8002000E)) throw new IOException("QueryTable.Name akzeptiert Getter-Argumente.");
            if (Call(queryTable, nameId, 1, ref args) != MemberNotFound) throw new IOException("QueryTable.Name akzeptiert Methodenaufruf.");
            if (Call(queryTable, nameId, 8, ref nameWrite) != MemberNotFound) throw new IOException("QueryTable.Name akzeptiert PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, nameId, 2, ref args) != MemberNotFound) throw new IOException("QueryTable.Name wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.Name: BSTR default, Unicode get/put, length limits, argument errors and object separation verified.");
            var fieldNames = Resolve(queryTable, "fIeLdNaMeS");
            if (fieldNames != FieldNamesId) throw new IOException("FieldNames-DISPID fehlt.");
            void ReadQueryBoolean(int member, bool expected)
            {
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    Marshal.ThrowExceptionForHR(Call(queryTable, member, flags, ref args, result));
                    if (Marshal.ReadInt16(result) != 11 || Marshal.ReadInt16(result, 8) != (expected ? -1 : 0)) throw new IOException("QueryTable-Eigenschaft liefert falschen VT_BOOL-Wert.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            ReadQueryBoolean(fieldNames, true);
            VariantClear(argument); Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            var fieldWrite = new Parameters { Arguments = argument, Count = 1, NamedIds = ids, NamedCount = 1 };
            foreach (short value in new short[] { 0, -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, fieldNames, 4, ref fieldWrite));
                ReadQueryBoolean(fieldNames, value != 0);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, fieldNames, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("FieldNames akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(fieldNames, false);
            if (ReadQueryName() != new string('N', 255)) throw new IOException("FieldNames verändert QueryTable.Name.");
            if (Call(queryTable, fieldNames, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("FieldNames akzeptiert Getter-Argumente.");
            if (Call(queryTable, fieldNames, 1, ref args) != MemberNotFound) throw new IOException("FieldNames akzeptiert Methodenaufruf.");
            if (Call(queryTable, fieldNames, 8, ref fieldWrite) != MemberNotFound) throw new IOException("FieldNames akzeptiert PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, fieldNames, 2, ref args) != MemberNotFound) throw new IOException("FieldNames wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.FieldNames: default true, VT_BOOL get/put, unchanged name and argument errors verified.");
            var rowNumbers = Resolve(queryTable, "rOwNuMbErS");
            if (rowNumbers != RowNumbersId) throw new IOException("RowNumbers-DISPID fehlt.");
            ReadQueryBoolean(rowNumbers, false);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, rowNumbers, 4, ref fieldWrite));
                ReadQueryBoolean(rowNumbers, value != 0);
                ReadQueryBoolean(fieldNames, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, rowNumbers, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("RowNumbers akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(rowNumbers, false);
            if (Call(queryTable, rowNumbers, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("RowNumbers akzeptiert Getter-Argumente.");
            if (Call(queryTable, rowNumbers, 1, ref args) != MemberNotFound || Call(queryTable, rowNumbers, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("RowNumbers akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, rowNumbers, 2, ref args) != MemberNotFound) throw new IOException("RowNumbers wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.RowNumbers: diagnostic initial false, VT_BOOL get/put, independent FieldNames and argument errors verified.");
            var fillAdjacent = Resolve(queryTable, "fIlLaDjAcEnTfOrMuLaS");
            if (fillAdjacent != FillAdjacentFormulasId) throw new IOException("FillAdjacentFormulas-DISPID fehlt.");
            ReadQueryBoolean(fillAdjacent, false);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, fillAdjacent, 4, ref fieldWrite));
                ReadQueryBoolean(fillAdjacent, value != 0);
                ReadQueryBoolean(fieldNames, false); ReadQueryBoolean(rowNumbers, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, fillAdjacent, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("FillAdjacentFormulas akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(fillAdjacent, false);
            if (Call(queryTable, fillAdjacent, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("FillAdjacentFormulas akzeptiert Getter-Argumente.");
            if (Call(queryTable, fillAdjacent, 1, ref args) != MemberNotFound || Call(queryTable, fillAdjacent, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("FillAdjacentFormulas akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, fillAdjacent, 2, ref args) != MemberNotFound) throw new IOException("FillAdjacentFormulas wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.FillAdjacentFormulas: VT_BOOL get/put, independent flags and argument errors verified; no formulas changed.");
            var preserveFormatting = Resolve(queryTable, "pReSeRvEfOrMaTtInG");
            if (preserveFormatting != PreserveFormattingId) throw new IOException("PreserveFormatting-DISPID fehlt.");
            ReadQueryBoolean(preserveFormatting, true);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { 0, -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, preserveFormatting, 4, ref fieldWrite));
                ReadQueryBoolean(preserveFormatting, value != 0);
                ReadQueryBoolean(fieldNames, false); ReadQueryBoolean(rowNumbers, false); ReadQueryBoolean(fillAdjacent, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, preserveFormatting, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("PreserveFormatting akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(preserveFormatting, false);
            if (Call(queryTable, preserveFormatting, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("PreserveFormatting akzeptiert Getter-Argumente.");
            if (Call(queryTable, preserveFormatting, 1, ref args) != MemberNotFound || Call(queryTable, preserveFormatting, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("PreserveFormatting akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, preserveFormatting, 2, ref args) != MemberNotFound) throw new IOException("PreserveFormatting wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.PreserveFormatting: default true, VT_BOOL get/put, independent flags and argument errors verified; no formatting changed.");
            var refreshOnOpen = Resolve(queryTable, "rEfReShOnFiLeOpEn");
            if (refreshOnOpen != RefreshOnFileOpenId) throw new IOException("RefreshOnFileOpen-DISPID fehlt.");
            ReadQueryBoolean(refreshOnOpen, false);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, refreshOnOpen, 4, ref fieldWrite));
                ReadQueryBoolean(refreshOnOpen, value != 0);
                ReadQueryBoolean(fieldNames, false); ReadQueryBoolean(rowNumbers, false); ReadQueryBoolean(fillAdjacent, false); ReadQueryBoolean(preserveFormatting, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, refreshOnOpen, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("RefreshOnFileOpen akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(refreshOnOpen, false);
            if (Call(queryTable, refreshOnOpen, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("RefreshOnFileOpen akzeptiert Getter-Argumente.");
            if (Call(queryTable, refreshOnOpen, 1, ref args) != MemberNotFound || Call(queryTable, refreshOnOpen, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("RefreshOnFileOpen akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, refreshOnOpen, 2, ref args) != MemberNotFound) throw new IOException("RefreshOnFileOpen wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.RefreshOnFileOpen: default false, VT_BOOL get/put, independent flags and argument errors verified; no refresh started.");
            var refreshStyle = Resolve(queryTable, "rEfReShStYlE");
            if (refreshStyle != RefreshStyleId) throw new IOException("RefreshStyle-DISPID fehlt.");
            void ReadRefreshStyle(int expected)
            {
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    Marshal.ThrowExceptionForHR(Call(queryTable, refreshStyle, flags, ref args, result));
                    if (Marshal.ReadInt16(result) != 3 || Marshal.ReadInt32(result, 8) != expected) throw new IOException("RefreshStyle liefert falschen VT_I4-Wert.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            ReadRefreshStyle(1);
            Marshal.WriteInt32(ids, -3);
            foreach (short type in new short[] { 2, 3 })
                foreach (var value in new[] { 0, 1, 2 })
                {
                    Marshal.WriteInt16(argument, type); Marshal.WriteInt32(argument, 8, value);
                    Marshal.ThrowExceptionForHR(Call(queryTable, refreshStyle, 4, ref fieldWrite)); ReadRefreshStyle(value);
                }
            foreach (var invalidStyle in new[] { -1, 3, int.MinValue, int.MaxValue })
            {
                Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, invalidStyle);
                if (Call(queryTable, refreshStyle, 4, ref fieldWrite) != unchecked((int)0x80070057)) throw new IOException("RefreshStyle akzeptiert ungültigen Enumwert.");
                ReadRefreshStyle(2);
            }
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt16(argument, 8, -1);
            if (Call(queryTable, refreshStyle, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("RefreshStyle akzeptiert Boolean oder liefert keinen Argumentindex.");
            ReadRefreshStyle(2); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            if (Call(queryTable, refreshStyle, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("RefreshStyle akzeptiert Getter-Argumente.");
            if (Call(queryTable, refreshStyle, 1, ref args) != MemberNotFound || Call(queryTable, refreshStyle, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("RefreshStyle akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, refreshStyle, 2, ref args) != MemberNotFound) throw new IOException("RefreshStyle wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.RefreshStyle: VT_I2/I4 input, VT_I4 output, enum 0/1/2, invalid values and independent flags verified; no rows changed.");
            var savePassword = Resolve(queryTable, "sAvEpAsSwOrD");
            if (savePassword != SavePasswordId) throw new IOException("SavePassword-DISPID fehlt.");
            ReadQueryBoolean(savePassword, false);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, savePassword, 4, ref fieldWrite));
                ReadQueryBoolean(savePassword, value != 0);
                ReadRefreshStyle(2); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, savePassword, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("SavePassword akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(savePassword, false);
            if (Call(queryTable, savePassword, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("SavePassword akzeptiert Getter-Argumente.");
            if (Call(queryTable, savePassword, 1, ref args) != MemberNotFound || Call(queryTable, savePassword, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("SavePassword akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, savePassword, 2, ref args) != MemberNotFound) throw new IOException("SavePassword wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.SavePassword: VT_BOOL get/put, independent flags and argument errors verified; diagnostic option only.");
            var saveData = Resolve(queryTable, "sAvEdAtA");
            if (saveData != SaveDataId) throw new IOException("SaveData-DISPID fehlt.");
            ReadQueryBoolean(saveData, false);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, saveData, 4, ref fieldWrite));
                ReadQueryBoolean(saveData, value != 0);
                ReadQueryBoolean(savePassword, false); ReadRefreshStyle(2); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, saveData, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("SaveData akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(saveData, false);
            if (Call(queryTable, saveData, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("SaveData akzeptiert Getter-Argumente.");
            if (Call(queryTable, saveData, 1, ref args) != MemberNotFound || Call(queryTable, saveData, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("SaveData akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, saveData, 2, ref args) != MemberNotFound) throw new IOException("SaveData wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.SaveData: VT_BOOL get/put, independent flags and argument errors verified; diagnostic option only.");
            var adjustColumnWidth = Resolve(queryTable, "aDjUsTcOlUmNwIdTh");
            if (adjustColumnWidth != AdjustColumnWidthId) throw new IOException("AdjustColumnWidth-DISPID fehlt.");
            ReadQueryBoolean(adjustColumnWidth, true);
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt32(ids, -3);
            foreach (short value in new short[] { -1, 0 })
            {
                Marshal.WriteInt16(argument, 8, value);
                Marshal.ThrowExceptionForHR(Call(queryTable, adjustColumnWidth, 4, ref fieldWrite));
                ReadQueryBoolean(adjustColumnWidth, value != 0);
                ReadQueryBoolean(saveData, false); ReadQueryBoolean(savePassword, false); ReadRefreshStyle(2); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            }
            Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, 42);
            if (Call(queryTable, adjustColumnWidth, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("AdjustColumnWidth akzeptiert Nicht-Boolean oder liefert keinen Argumentindex.");
            ReadQueryBoolean(adjustColumnWidth, false);
            if (Call(queryTable, adjustColumnWidth, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("AdjustColumnWidth akzeptiert Getter-Argumente.");
            if (Call(queryTable, adjustColumnWidth, 1, ref args) != MemberNotFound || Call(queryTable, adjustColumnWidth, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("AdjustColumnWidth akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, adjustColumnWidth, 2, ref args) != MemberNotFound) throw new IOException("AdjustColumnWidth wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.AdjustColumnWidth: VT_BOOL get/put, independent flags and argument errors verified; diagnostic option only.");
            var refreshPeriod = Resolve(queryTable, "rEfReShPeRiOd");
            if (refreshPeriod != RefreshPeriodId) throw new IOException("RefreshPeriod-DISPID fehlt.");
            void ReadRefreshPeriod(int expected)
            {
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    Marshal.ThrowExceptionForHR(Call(queryTable, refreshPeriod, flags, ref args, result));
                    if (Marshal.ReadInt16(result) != 3 || Marshal.ReadInt32(result, 8) != expected) throw new IOException("RefreshPeriod liefert falschen VT_I4-Wert.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            ReadRefreshPeriod(0);
            Marshal.WriteInt32(ids, -3);
            foreach (short type in new short[] { 2, 3 })
                foreach (var value in new[] { 0, 1, 32767 })
                {
                    Marshal.WriteInt16(argument, type); Marshal.WriteInt32(argument, 8, value);
                    Marshal.ThrowExceptionForHR(Call(queryTable, refreshPeriod, 4, ref fieldWrite)); ReadRefreshPeriod(value);
                }
            foreach (var invalidStyle in new[] { -1, 32768, int.MinValue, int.MaxValue })
            {
                Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, invalidStyle);
                if (Call(queryTable, refreshPeriod, 4, ref fieldWrite) != unchecked((int)0x80070057)) throw new IOException("RefreshPeriod akzeptiert ungültiges Intervall.");
                ReadRefreshPeriod(32767);
            }
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt16(argument, 8, -1);
            if (Call(queryTable, refreshPeriod, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("RefreshPeriod akzeptiert Boolean oder liefert keinen Argumentindex.");
            ReadRefreshPeriod(32767); ReadRefreshStyle(2); ReadQueryBoolean(saveData, false); ReadQueryBoolean(adjustColumnWidth, false); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            if (Call(queryTable, refreshPeriod, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("RefreshPeriod akzeptiert Getter-Argumente.");
            if (Call(queryTable, refreshPeriod, 1, ref args) != MemberNotFound || Call(queryTable, refreshPeriod, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("RefreshPeriod akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, refreshPeriod, 2, ref args) != MemberNotFound) throw new IOException("RefreshPeriod wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.RefreshPeriod: VT_I2/I4 input, VT_I4 output, interval 0..32767, invalid values and independent flags verified; no timer scheduled.");
            var textFileParseType = Resolve(queryTable, "tExTfIlEpArSeTyPe");
            if (textFileParseType != TextFileParseTypeId) throw new IOException("TextFileParseType-DISPID fehlt.");
            void ReadTextFileParseType(int expected)
            {
                foreach (ushort flags in new ushort[] { 2, 3 })
                {
                    Marshal.ThrowExceptionForHR(Call(queryTable, textFileParseType, flags, ref args, result));
                    if (Marshal.ReadInt16(result) != 3 || Marshal.ReadInt32(result, 8) != expected) throw new IOException("TextFileParseType liefert falschen VT_I4-Wert.");
                    Marshal.ThrowExceptionForHR(VariantClear(result));
                }
            }
            ReadTextFileParseType(1);
            Marshal.WriteInt32(ids, -3);
            foreach (short type in new short[] { 2, 3 })
                foreach (var value in new[] { 1, 2 })
                {
                    Marshal.WriteInt16(argument, type); Marshal.WriteInt32(argument, 8, value);
                    Marshal.ThrowExceptionForHR(Call(queryTable, textFileParseType, 4, ref fieldWrite)); ReadTextFileParseType(value);
                }
            foreach (var invalidStyle in new[] { -1, 0, 3, int.MinValue, int.MaxValue })
            {
                Marshal.WriteInt16(argument, 3); Marshal.WriteInt32(argument, 8, invalidStyle);
                if (Call(queryTable, textFileParseType, 4, ref fieldWrite) != unchecked((int)0x80070057)) throw new IOException("TextFileParseType akzeptiert ungültigen Enumwert.");
                ReadTextFileParseType(2);
            }
            Marshal.WriteInt16(argument, 11); Marshal.WriteInt16(argument, 8, -1);
            if (Call(queryTable, textFileParseType, 4, ref fieldWrite, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("TextFileParseType akzeptiert Boolean oder liefert keinen Argumentindex.");
            ReadTextFileParseType(2); ReadRefreshStyle(2); ReadRefreshPeriod(32767); ReadQueryBoolean(saveData, false); ReadQueryBoolean(adjustColumnWidth, false); ReadQueryBoolean(refreshOnOpen, false); ReadQueryBoolean(preserveFormatting, false);
            if (Call(queryTable, textFileParseType, 2, ref fieldWrite) != unchecked((int)0x8002000E)) throw new IOException("TextFileParseType akzeptiert Getter-Argumente.");
            if (Call(queryTable, textFileParseType, 1, ref args) != MemberNotFound || Call(queryTable, textFileParseType, 8, ref fieldWrite) != MemberNotFound)
                throw new IOException("TextFileParseType akzeptiert Methode/PROPERTYPUTREF.");
            foreach (var other in new[] { returnedApp, collection, activeSheet, range, queryTables })
                if (Call(other, textFileParseType, 2, ref args) != MemberNotFound) throw new IOException("TextFileParseType wird auf fremden Objekten angeboten.");
            Console.WriteLine("QueryTable.TextFileParseType: VT_I2/I4 input, VT_I4 output, enum 1/2, invalid values and independent flags verified; no text file parsed.");
            ProbeTextImportOptions(queryTable, returnedApp);
            var refresh = Resolve(queryTable, "rEfReSh");
            if (refresh != RefreshId || Call(queryTable, refresh, 2, ref args) != MemberNotFound)
                throw new IOException("Refresh member boundaries failed.");
            VariantClear(argument); Marshal.GetNativeVariantForObject(42, argument);
            var refreshArgs = new Parameters { Arguments = argument, Count = 1 };
            if (Call(queryTable, refresh, 1, ref refreshArgs, argumentError: ids + 4) != unchecked((int)0x80020005) || Marshal.ReadInt32(ids, 4) != 0)
                throw new IOException("Refresh type error/argument index failed.");
            refreshArgs.Count = 2;
            if (Call(queryTable, refresh, 1, ref refreshArgs) != unchecked((int)0x8002000E)) throw new IOException("Refresh accepts excess arguments.");
            if (Call(queryTable, refresh, 1, ref args) != unchecked((int)0x80004001)) throw new IOException("Diagnostic Refresh must not claim import success.");
            Console.WriteLine("QueryTable.Refresh: method/argument errors and explicit diagnostic refusal verified; no import.");
            var quit = Resolve(returnedApp, "qUiT");
            var invalid = new Parameters { Arguments = result, Count = 1 };
            if (Call(returnedApp, quit, 1, ref invalid) != unchecked((int)0x8002000E)) throw new IOException("Quit akzeptiert Argumente.");
            if (Call(returnedApp, quit, 2, ref args) != MemberNotFound) throw new IOException("Quit akzeptiert PROPERTYGET.");
            Marshal.ThrowExceptionForHR(Call(returnedApp, quit, 1, ref args));
            Marshal.ThrowExceptionForHR(Call(returnedApp, quit, 3, ref args)); // Idempotent diagnostic cleanup.
            if (Call(returnedApp, VersionId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("Application bleibt nach Quit aktiv.");
            if (Call(collection, ApplicationId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("Workbooks bleibt nach Quit aktiv.");
            if (Call(activeSheet, ApplicationId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("Worksheet bleibt nach Quit aktiv.");
            if (Call(activeSheet, ProtectContentsId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("ProtectContents bleibt nach Quit aktiv.");
            if (Call(range, ApplicationId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("Range bleibt nach Quit aktiv.");
            if (Call(range, SelectId, 1, ref args) != unchecked((int)0x800401FD)) throw new IOException("Range.Select bleibt nach Quit aktiv.");
            if (Call(queryTables, ApplicationId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("QueryTables bleibt nach Quit aktiv.");
            if (Call(queryTable, ApplicationId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("QueryTable bleibt nach Quit aktiv.");
            if (Call(queryTable, NameId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("QueryTable.Name bleibt nach Quit aktiv.");
            if (Call(queryTable, FieldNamesId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("FieldNames bleibt nach Quit aktiv.");
            if (Call(queryTable, RowNumbersId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("RowNumbers bleibt nach Quit aktiv.");
            if (Call(queryTable, FillAdjacentFormulasId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("FillAdjacentFormulas bleibt nach Quit aktiv.");
            if (Call(queryTable, PreserveFormattingId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("PreserveFormatting bleibt nach Quit aktiv.");
            if (Call(queryTable, RefreshOnFileOpenId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("RefreshOnFileOpen bleibt nach Quit aktiv.");
            if (Call(queryTable, RefreshStyleId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("RefreshStyle bleibt nach Quit aktiv.");
            if (Call(queryTable, TextFileParseTypeId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("TextFileParseType bleibt nach Quit aktiv.");
            if (Call(queryTable, RefreshPeriodId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("RefreshPeriod bleibt nach Quit aktiv.");
            if (Call(queryTable, SavePasswordId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("SavePassword bleibt nach Quit aktiv.");
            if (Call(queryTable, SaveDataId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("SaveData bleibt nach Quit aktiv.");
            if (Call(queryTable, AdjustColumnWidthId, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException("AdjustColumnWidth bleibt nach Quit aktiv.");
            if (Call(queryTable, RefreshId, 1, ref args) != unchecked((int)0x800401FD)) throw new IOException("Refresh remains active after Quit.");
            foreach (var option in TextOptionsById.Values)
                if (Call(queryTable, option.Id, 2, ref args) != unchecked((int)0x800401FD)) throw new IOException(option.Name + " bleibt nach Quit aktiv.");
            Console.WriteLine("Workbooks/Quit: distinct collection, parent lifetime, object separation and cleanup verified.");
        }
        finally
        {
            VariantClear(result);
            VariantClear(argument); VariantClear(argument + size); VariantClear(argument + size * 2);
            if (workbook != 0) Marshal.Release(workbook);
            if (activeSheet != 0) Marshal.Release(activeSheet);
            if (range != 0) Marshal.Release(range);
            if (queryTables != 0) Marshal.Release(queryTables);
            if (queryTable != 0) Marshal.Release(queryTable);
            if (returnedApp != 0) Marshal.Release(returnedApp);
            if (collection != 0) Marshal.Release(collection);
            if (app != 0) Marshal.Release(app);
            Marshal.FreeHGlobal(result); Marshal.FreeHGlobal(argument); Marshal.FreeHGlobal(nameArray); Marshal.FreeHGlobal(ids);
        }
    }
    [DllImport("ole32.dll")] private static extern int CoInitializeEx(nint reserved, uint flags);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    [DllImport("user32.dll", SetLastError = true)] private static extern bool PostThreadMessage(uint thread, uint message, nuint wParam, nint lParam);
    [DllImport("oleaut32.dll")] private static extern int VariantClear(nint variant);
    [DllImport("ole32.dll")] private static extern void CoUninitialize();
    [DllImport("ole32.dll")] private static extern int CoRegisterClassObject(ref Guid clsid, nint factory, uint context, uint flags, out uint cookie);
    [DllImport("ole32.dll")] private static extern int CoRevokeClassObject(uint cookie);
    [DllImport("ole32.dll")] private static extern int CoSuspendClassObjects();
    [DllImport("ole32.dll")] private static extern int CoResumeClassObjects();
    [DllImport("ole32.dll")] private static extern int CoCreateInstance(ref Guid clsid, nint outer, uint context, ref Guid iid, out nint result);
    [DllImport("user32.dll", SetLastError = true)] private static extern int GetMessage(out Message msg, nint window, uint min, uint max);
    [DllImport("user32.dll")] private static extern bool TranslateMessage(ref Message msg);
    [DllImport("user32.dll")] private static extern nint DispatchMessage(ref Message msg);
    [DllImport("user32.dll", SetLastError = true)] private static extern nuint SetTimer(nint window, nuint id, uint interval, nint callback);
    [DllImport("user32.dll")] private static extern bool KillTimer(nint window, nuint id);
}
