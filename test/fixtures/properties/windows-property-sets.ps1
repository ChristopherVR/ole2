# Writes windows-types.ole, or reads property sets, through the property set functions of Windows
# (ole32), to compare them with createOlePropertySetStream and editOlePropertySets.
# Without -Read it writes a new compound file with one value of every type that
# Windows stores in a simple property set. With -Read it prints the values of
# every property of an existing file as JSON.
param([Parameter(Mandatory)][string]$Path,[switch]$Read,[Guid]$Fmtid='F29F85E0-4FF9-1068-AB91-08002B27B3D9')
$ErrorActionPreference='Stop'
Add-Type -IgnoreWarnings -TypeDefinition @'
#pragma warning disable CS0618
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
[StructLayout(LayoutKind.Explicit, Size = 24)] public struct PropVariant {
	[FieldOffset(0)] public ushort vt;
	[FieldOffset(8)] public long number;
	[FieldOffset(8)] public int count;
	[FieldOffset(8)] public IntPtr pointer;
	[FieldOffset(16)] public IntPtr items;
}
[StructLayout(LayoutKind.Sequential)] public struct StatPropStg { public IntPtr name; public uint id; public ushort vt; }
[ComImport, Guid("00000139-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumStatPropStg { [PreserveSig] int Next(uint count, out StatPropStg item, out uint fetched); void Skip(uint c); void Reset(); void Clone(out IEnumStatPropStg e); }
[ComImport, Guid("00000138-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPropertyStorage {
	[PreserveSig] int ReadMultiple(uint count, IntPtr specs, IntPtr values);
	void WriteMultiple(uint count, IntPtr specs, IntPtr values, uint firstName);
	void DeleteMultiple(uint count, IntPtr specs);
	void ReadPropertyNames(); void WritePropertyNames(); void DeletePropertyNames();
	void Commit(uint flags); void Revert(); void Enum(out IEnumStatPropStg items);
}
[ComImport, Guid("0000013A-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPropertySetStorage {
	void Create(ref Guid fmtid, IntPtr clsid, uint flags, uint mode, out IPropertyStorage storage);
	void Open(ref Guid fmtid, uint mode, out IPropertyStorage storage);
}
public static class PropertySets {
	[DllImport("ole32", CharSet = CharSet.Unicode, PreserveSig = false)] static extern void StgCreateStorageEx(string name, uint mode, uint format, uint attributes, IntPtr options, IntPtr security, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);
	[DllImport("ole32", CharSet = CharSet.Unicode, PreserveSig = false)] static extern void StgOpenStorageEx(string name, uint mode, uint format, uint attributes, IntPtr options, IntPtr security, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);
	[DllImport("propsys", PreserveSig = false)] static extern void PropVariantToVariant(ref PropVariant value, IntPtr variant);
	[DllImport("ole32")] static extern int PropVariantClear(ref PropVariant value);
	static Guid iid = new Guid("0000013A-0000-0000-C000-000000000046");
	static readonly Guid Clsid = new Guid("12345678-9ABC-DEF0-0123-456789ABCDEF");
	/// PROPSPEC: a kind (1: by id) and the id in a pointer-sized union.
	static IntPtr Spec(uint id) { IntPtr p = Marshal.AllocCoTaskMem(16); Marshal.WriteInt64(p, 1); Marshal.WriteInt64(p, 8, id); return p; }
	static PropVariant Of(int vt, long number) { return new PropVariant { vt = (ushort)vt, number = number }; }
	static PropVariant Text(int vt, string text) { return new PropVariant { vt = (ushort)vt, pointer = vt == 30 ? Marshal.StringToCoTaskMemAnsi(text) : vt == 31 ? Marshal.StringToCoTaskMemUni(text) : Marshal.StringToBSTR(text) }; }
	static IntPtr Bytes(byte[] data) { IntPtr p = Marshal.AllocCoTaskMem(data.Length); Marshal.Copy(data, 0, p, data.Length); return p; }
	static PropVariant Counted(int vt, int count, byte[] data) { return new PropVariant { vt = (ushort)vt, count = count, items = Bytes(data) }; }
	static PropVariant Pointers(int vt, params string[] texts) {
		IntPtr p = Marshal.AllocCoTaskMem(8 * texts.Length);
		for (int i = 0; i < texts.Length; i++) Marshal.WriteIntPtr(p, i * 8, Text(vt, texts[i]).pointer);
		return new PropVariant { vt = (ushort)(0x1000 + vt), count = texts.Length, items = p };
	}
	static PropVariant Clipboard(int format, byte[] data) {
		IntPtr p = Marshal.AllocCoTaskMem(16);
		Marshal.WriteInt32(p, data.Length + 4); Marshal.WriteInt32(p, 4, format); Marshal.WriteIntPtr(p, 8, Bytes(data));
		return new PropVariant { vt = 71, pointer = p };
	}
	/// A SAFEARRAY, or a DECIMAL, as .NET stores it in a VARIANT.
	static PropVariant Managed(object value, int vt) {
		IntPtr p = Marshal.AllocCoTaskMem(24);
		Marshal.GetNativeVariantForObject(value, p);
		var result = (PropVariant)Marshal.PtrToStructure(p, typeof(PropVariant));
		if (vt != 0) result.vt = (ushort)vt;
		return result;
	}
	static byte[] Raw<T>(T[] values, int size) { var bytes = new byte[values.Length * size]; Buffer.BlockCopy(values, 0, bytes, 0, bytes.Length); return bytes; }
	static Array Based(int[] lower, int[] sizes, Type type, Func<int, object> item) {
		Array array = Array.CreateInstance(type, sizes, lower);
		var at = (int[])lower.Clone(); int n = 0;
		while (true) {
			array.SetValue(item(n++), at);
			int d = sizes.Length - 1;
			while (d >= 0 && ++at[d] == lower[d] + sizes[d]) { at[d] = lower[d]; d--; }
			if (d < 0) return array;
		}
	}
	public static void Write(string path, Guid fmtid) {
		object root; StgCreateStorageEx(path, 0x00001012, 0, 0, IntPtr.Zero, IntPtr.Zero, ref iid, out root);
		IPropertyStorage storage; ((IPropertySetStorage)root).Create(ref fmtid, IntPtr.Zero, 2, 0x1012, out storage);
		var guids = new byte[32]; Clsid.ToByteArray().CopyTo(guids, 0); fmtid.ToByteArray().CopyTo(guids, 16);
		var values = new List<PropVariant> {
			Of(0, 0), Of(1, 0), Of(2, -2), Of(3, -70000), Of(4, BitConverter.SingleToInt32Bits(0.5f)), Of(5, BitConverter.DoubleToInt64Bits(Math.PI)), Of(6, -12345), Of(7, BitConverter.DoubleToInt64Bits(45000.25)),
			Text(8, "bstr"), Of(10, 0x80004005), Of(11, 0xffff), Managed(-1234567890123.4567m, 0), Of(16, -5 & 0xff), Of(17, 250), Of(18, 65000), Of(19, 4000000000), Of(20, -5000000000), Of(21, -1), Of(22, -7), Of(23, 4000000001),
			Text(30, "caf\u00e9"), Text(31, "\u65e5\u672c"), Of(64, 133500000000000000), Counted(65, 3, new byte[] { 1, 2, 3 }), Clipboard(-1, new byte[] { 3, 0, 0, 0, 9 }), new PropVariant { vt = 72, pointer = Bytes(Clsid.ToByteArray()) },
			Counted(0x1002, 3, Raw(new short[] { 1, -2, 3 }, 2)), Counted(0x1003, 2, Raw(new int[] { 1, -2 }, 4)), Counted(0x1004, 1, Raw(new float[] { 1.5f }, 4)), Counted(0x1005, 2, Raw(new double[] { 1.25, -2 }, 8)),
			Counted(0x1006, 1, Raw(new long[] { 10000 }, 8)), Counted(0x1007, 1, Raw(new double[] { 2.5 }, 8)), Pointers(8, "a", "bcd"), Counted(0x100a, 1, Raw(new int[] { 5 }, 4)), Counted(0x100b, 3, Raw(new short[] { -1, 0, -1 }, 2)),
			Counted(0x1010, 3, new byte[] { 1, 255, 3 }), Counted(0x1011, 5, new byte[] { 1, 2, 3, 4, 255 }), Counted(0x1012, 1, Raw(new ushort[] { 65535 }, 2)), Counted(0x1013, 1, Raw(new uint[] { 4000000000 }, 4)),
			Counted(0x1014, 1, Raw(new long[] { -9 }, 8)), Counted(0x1015, 1, Raw(new ulong[] { 9 }, 8)), Pointers(30, "ab", "c", "defg"), Pointers(31, "ab", "c"), Counted(0x1040, 2, Raw(new long[] { 1, 2 }, 8)), Counted(0x1048, 2, guids),
			Managed(new short[] { 1, 2, 3 }, 0), Managed(Based(new[] { 1, -2 }, new[] { 2, 3 }, typeof(int), n => n), 0), Managed(new float[] { 1.5f }, 0), Managed(new double[] { 1.5, 2.5 }, 0), Managed(new[] { new CurrencyWrapper(1.5m), new CurrencyWrapper(-2m) }, 0),
			Managed(new[] { DateTime.FromOADate(45000.25) }, 0), Managed(new[] { "one", "", "three" }, 0), Managed(new[] { new ErrorWrapper(5) }, 0), Managed(new[] { true, false, true }, 0), Managed(new object[] { 7, "text", 1.5, true, (short)-3, 2.25m }, 0),
			Managed(new[] { 1.5m, -2.25m }, 0), Managed(new sbyte[] { -1, 2 }, 0), Managed(new byte[] { 1, 2, 3 }, 0), Managed(new ushort[] { 9 }, 0), Managed(new uint[] { 4000000000 }, 0),
		};
		for (int i = 0; i < values.Count; i++) {
			IntPtr value = Marshal.AllocCoTaskMem(24);
			Marshal.StructureToPtr(values[i], value, false);
			try { storage.WriteMultiple(1, Spec((uint)i + 2), value, 2); }
			catch (Exception error) { Console.WriteLine("Windows does not store type 0x" + values[i].vt.ToString("x4") + ": " + error.Message); }
		}
		storage.Commit(0);
		Marshal.ReleaseComObject(storage); Marshal.ReleaseComObject(root);
	}
	static string Show(object value) {
		if (value == null) return "null";
		var array = value as Array;
		if (array == null) return value is IFormattable ? ((IFormattable)value).ToString(null, System.Globalization.CultureInfo.InvariantCulture) : value.ToString();
		var parts = new List<string>(); foreach (object item in array) parts.Add(Show(item));
		var bounds = ""; for (int d = 0; d < array.Rank; d++) bounds += (d > 0 ? "," : "") + array.GetLowerBound(d) + ".." + array.GetUpperBound(d);
		return "[" + bounds + "]{" + string.Join(";", parts) + "}";
	}
	public static List<string> Read(string path, Guid fmtid) {
		object root; StgOpenStorageEx(path, 0x10, 0, 0, IntPtr.Zero, IntPtr.Zero, ref iid, out root);
		var result = new List<string>();
		try {
			IPropertyStorage storage; ((IPropertySetStorage)root).Open(ref fmtid, 0x10, out storage);
			IEnumStatPropStg items; storage.Enum(out items);
			StatPropStg item; uint fetched;
			while (items.Next(1, out item, out fetched) == 0 && fetched == 1) {
				IntPtr value = Marshal.AllocCoTaskMem(24);
				int hr = storage.ReadMultiple(1, Spec(item.id), value);
				if (hr < 0) { result.Add(item.id + " error " + hr.ToString("x8")); continue; }
				var stored = (PropVariant)Marshal.PtrToStructure(value, typeof(PropVariant));
				IntPtr variant = Marshal.AllocCoTaskMem(24); string text;
				try {
					for (int i = 0; i < 3; i++) Marshal.WriteInt64(variant, i * 8, 0);
					// Conversion to a VARIANT covers most types; BLOB and clipboard data have no such form.
					bool isArray = (stored.vt & 0x2000) != 0;
					if (isArray || stored.vt == 14) Marshal.StructureToPtr(stored, variant, false); else PropVariantToVariant(ref stored, variant);
					text = Show(Marshal.GetObjectForNativeVariant(variant));
				} catch (Exception error) { text = "(" + error.GetType().Name + ")"; }
				result.Add(item.id + " " + stored.vt.ToString("x4") + " " + text);
			}
			Marshal.ReleaseComObject(storage);
		} finally { Marshal.ReleaseComObject(root); }
		return result;
	}
}
'@
$full=[IO.Path]::GetFullPath($Path)
if($Read){[PropertySets]::Read($full,$Fmtid)}else{[PropertySets]::Write($full,$Fmtid)}
