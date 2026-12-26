# Writes windows-storage.ole, or reads one, through the property set functions of Windows (ole32):
# a property set that is a storage, with a value of each type that needs one ([MS-OLEPS] 2.22).
# -Read prints every property, and the content of the streams and storages that hold values.
param([Parameter(Mandatory)][string]$Path,[switch]$Read,[Guid]$Fmtid='01234567-89AB-CDEF-0123-456789ABCDEF')
$ErrorActionPreference='Stop'
Add-Type -IgnoreWarnings -TypeDefinition @'
#pragma warning disable CS0618
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
[StructLayout(LayoutKind.Explicit, Size = 24)] public struct PropVariant {
	[FieldOffset(0)] public ushort vt;
	[FieldOffset(8)] public long number;
	[FieldOffset(8)] public IntPtr pointer;
}
[StructLayout(LayoutKind.Sequential)] public struct StatPropStg { public IntPtr name; public uint id; public ushort vt; }
[ComImport, Guid("00000139-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumStatPropStg { [PreserveSig] int Next(uint count, out StatPropStg item, out uint fetched); void Skip(uint c); void Reset(); void Clone(out IEnumStatPropStg e); }
[ComImport, Guid("0000000D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumStatStg { [PreserveSig] int Next(uint count, out System.Runtime.InteropServices.ComTypes.STATSTG item, out uint fetched); void Skip(uint c); void Reset(); void Clone(out IEnumStatStg e); }
[ComImport, Guid("00000138-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPropertyStorage {
	[PreserveSig] int ReadMultiple(uint count, IntPtr specs, IntPtr values);
	void WriteMultiple(uint count, IntPtr specs, IntPtr values, uint firstName);
	void DeleteMultiple(uint count, IntPtr specs);
	void ReadPropertyNames();
	void WritePropertyNames(uint count, [MarshalAs(UnmanagedType.LPArray)] uint[] ids, [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr)] string[] names);
	void DeletePropertyNames();
	void Commit(uint flags); void Revert(); void Enum(out IEnumStatPropStg items);
}
[ComImport, Guid("0000013A-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IPropertySetStorage {
	void Create(ref Guid fmtid, ref Guid clsid, uint flags, uint mode, out IPropertyStorage storage);
	void Open(ref Guid fmtid, uint mode, out IPropertyStorage storage);
}
[ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IStorage {
	void CreateStream([MarshalAs(UnmanagedType.LPWStr)] string name, uint mode, uint r1, uint r2, out IStream stream);
	void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr r1, uint mode, uint r2, out IStream stream);
	void CreateStorage([MarshalAs(UnmanagedType.LPWStr)] string name, uint mode, uint r1, uint r2, out IStorage storage);
	void OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr priority, uint mode, IntPtr exclude, uint reserved, out IStorage storage);
	void CopyTo(uint count, IntPtr iids, IntPtr names, IStorage target);
	void MoveElementTo(); void Commit(uint flags); void Revert();
	void EnumElements(uint r1, IntPtr r2, uint r3, out IEnumStatStg items);
}
public static class PropertyStorage {
	[DllImport("ole32", CharSet = CharSet.Unicode, PreserveSig = false)] static extern void StgCreateStorageEx(string name, uint mode, uint format, uint attributes, IntPtr options, IntPtr security, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);
	[DllImport("ole32", CharSet = CharSet.Unicode, PreserveSig = false)] static extern void StgOpenStorageEx(string name, uint mode, uint format, uint attributes, IntPtr options, IntPtr security, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object result);
	[DllImport("ole32", PreserveSig = false)] static extern void CreateILockBytesOnHGlobal(IntPtr memory, bool release, [MarshalAs(UnmanagedType.IUnknown)] out object bytes);
	[DllImport("ole32", PreserveSig = false)] static extern void StgCreateDocfileOnILockBytes([MarshalAs(UnmanagedType.IUnknown)] object bytes, uint mode, uint reserved, out IStorage storage);
	[DllImport("ole32", PreserveSig = false)] static extern void CreateStreamOnHGlobal(IntPtr memory, bool release, out IStream stream);
	static Guid iid = new Guid("0000013A-0000-0000-C000-000000000046");
	public static readonly Guid Clsid = new Guid("12345678-9ABC-DEF0-0123-456789ABCDEF");
	static readonly Guid Version = new Guid("F984CA48-CA23-470B-8394-220177907AAD");
	static IntPtr Spec(uint id) { IntPtr p = Marshal.AllocCoTaskMem(16); Marshal.WriteInt64(p, 1); Marshal.WriteInt64(p, 8, id); return p; }
	static IStream Memory(string text) {
		IStream stream; CreateStreamOnHGlobal(IntPtr.Zero, true, out stream);
		Fill(stream, text); stream.Seek(0, 0, IntPtr.Zero); return stream;
	}
	static void Fill(IStream stream, string text) { byte[] data = Encoding.UTF8.GetBytes(text); stream.Write(data, data.Length, IntPtr.Zero); }
	static IStorage MemoryStorage(string text) {
		object bytes; CreateILockBytesOnHGlobal(IntPtr.Zero, true, out bytes);
		IStorage storage; StgCreateDocfileOnILockBytes(bytes, 0x1012, 0, out storage);
		IStream stream; storage.CreateStream("Part", 0x1012, 0, 0, out stream); Fill(stream, text); Marshal.ReleaseComObject(stream);
		IStorage inner; storage.CreateStorage("Inner", 0x1012, 0, 0, out inner);
		inner.CreateStream("Deep", 0x1012, 0, 0, out stream); Fill(stream, text + " deep"); Marshal.ReleaseComObject(stream); Marshal.ReleaseComObject(inner);
		storage.Commit(0); return storage;
	}
	static PropVariant Of(int vt, object item) { return new PropVariant { vt = (ushort)vt, pointer = item is IStream ? Marshal.GetComInterfaceForObject(item, typeof(IStream)) : Marshal.GetComInterfaceForObject(item, typeof(IStorage)) }; }
	static PropVariant Versioned(IStream stream) {
		IntPtr p = Marshal.AllocCoTaskMem(24); Marshal.Copy(Version.ToByteArray(), 0, p, 16); Marshal.WriteIntPtr(p, 16, Marshal.GetComInterfaceForObject(stream, typeof(IStream)));
		return new PropVariant { vt = 73, pointer = p };
	}
	public static void Write(string path, Guid fmtid) {
		object root; StgCreateStorageEx(path, 0x1012, 0, 0, IntPtr.Zero, IntPtr.Zero, ref iid, out root);
		Guid clsid = Clsid;
		// 1: the set needs a storage (PROPSETFLAG_NONSIMPLE).
		IPropertyStorage storage; ((IPropertySetStorage)root).Create(ref fmtid, ref clsid, 1, 0x1012, out storage);
		var values = new List<PropVariant> {
			new PropVariant { vt = 3, number = 7 }, new PropVariant { vt = 31, pointer = Marshal.StringToCoTaskMemUni("plain") },
			Of(66, Memory("a stream")), Of(67, MemoryStorage("a storage")), Of(68, Memory("a streamed object")), Of(69, MemoryStorage("a stored object")), Versioned(Memory("a versioned stream")),
		};
		for (int i = 0; i < values.Count; i++) {
			IntPtr value = Marshal.AllocCoTaskMem(24); Marshal.StructureToPtr(values[i], value, false);
			storage.WriteMultiple(1, Spec((uint)i + 2), value, 2);
		}
		storage.WritePropertyNames(2, new uint[] { 4, 5 }, new[] { "Drawing", "Parts" });
		storage.Commit(0);
		Marshal.ReleaseComObject(storage); Marshal.ReleaseComObject(root);
	}
	static string Text(IStream stream) {
		var data = new byte[4096]; IntPtr read = Marshal.AllocCoTaskMem(4); stream.Read(data, data.Length, read);
		return "\"" + Encoding.UTF8.GetString(data, 0, Marshal.ReadInt32(read)) + "\"";
	}
	static string Show(IStorage storage) {
		IEnumStatStg items; storage.EnumElements(0, IntPtr.Zero, 0, out items);
		var parts = new List<string>(); System.Runtime.InteropServices.ComTypes.STATSTG item; uint fetched;
		while (items.Next(1, out item, out fetched) == 0 && fetched == 1) {
			if (item.type == 1) { IStorage inner; storage.OpenStorage(item.pwcsName, IntPtr.Zero, 0x10, IntPtr.Zero, 0, out inner); parts.Add(item.pwcsName + "/" + Show(inner)); }
			else { IStream stream; storage.OpenStream(item.pwcsName, IntPtr.Zero, 0x10, 0, out stream); parts.Add(item.pwcsName + "=" + Text(stream)); }
		}
		return "{" + string.Join(", ", parts) + "}";
	}
	public static List<string> Read(string path, Guid fmtid) {
		object root; StgOpenStorageEx(path, 0x10, 0, 0, IntPtr.Zero, IntPtr.Zero, ref iid, out root);
		var result = new List<string>();
		IPropertyStorage storage; ((IPropertySetStorage)root).Open(ref fmtid, 0x10, out storage);
		IEnumStatPropStg items; storage.Enum(out items);
		StatPropStg item; uint fetched;
		while (items.Next(1, out item, out fetched) == 0 && fetched == 1) {
			IntPtr value = Marshal.AllocCoTaskMem(24);
			int hr = storage.ReadMultiple(1, Spec(item.id), value);
			string name = item.name == IntPtr.Zero ? "" : " " + Marshal.PtrToStringUni(item.name);
			if (hr < 0) { result.Add(item.id + name + " error " + hr.ToString("x8")); continue; }
			var stored = (PropVariant)Marshal.PtrToStructure(value, typeof(PropVariant)); string text;
			switch (stored.vt) {
				case 66: case 68: text = Text((IStream)Marshal.GetObjectForIUnknown(stored.pointer)); break;
				case 67: case 69: text = Show((IStorage)Marshal.GetObjectForIUnknown(stored.pointer)); break;
				case 73: var guid = new byte[16]; Marshal.Copy(stored.pointer, guid, 0, 16); text = new Guid(guid) + " " + Text((IStream)Marshal.GetObjectForIUnknown(Marshal.ReadIntPtr(stored.pointer, 16))); break;
				case 30: text = Marshal.PtrToStringAnsi(stored.pointer); break;
				case 31: text = Marshal.PtrToStringUni(stored.pointer); break;
				default: text = stored.number.ToString(); break;
			}
			result.Add(item.id + name + " " + stored.vt.ToString("x4") + " " + text);
		}
		return result;
	}
}
'@
$full=[IO.Path]::GetFullPath($Path)
if($Read){[PropertyStorage]::Read($full,$Fmtid)}else{[PropertyStorage]::Write($full,$Fmtid)}
