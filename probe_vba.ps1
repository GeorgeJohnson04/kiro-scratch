$ErrorActionPreference = 'Stop'
$bin = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\binprobe\vbaProject.bin'
$out = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\binprobe\dir_dump.txt'

$cs = @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using STG = System.Runtime.InteropServices.ComTypes;

[ComImport, Guid("0000000d-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumSTATSTG
{
    [PreserveSig] int Next(int celt, [Out, MarshalAs(UnmanagedType.LPArray)] STG.STATSTG[] rgelt, IntPtr pceltFetched);
    [PreserveSig] int Skip(int celt);
    void Reset();
    void Clone(out IEnumSTATSTG ppenum);
}

[ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IStorage
{
    void CreateStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, int grfMode, int r1, int r2, out STG.IStream ppstm);
    void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr r1, int grfMode, int r2, out STG.IStream ppstm);
    void CreateStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, int grfMode, int r1, int r2, out IStorage ppstg);
    void OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IStorage pstgPriority, int grfMode, IntPtr snbExclude, int reserved, out IStorage ppstg);
    void CopyTo(int ciidExclude, IntPtr rgiidExclude, IntPtr snbExclude, IStorage pstgDest);
    void MoveElementTo([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IStorage pstgDest, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName, int grfFlags);
    void Commit(int grfCommitFlags);
    void Revert();
    void EnumElements(int reserved1, IntPtr reserved2, int reserved3, out IEnumSTATSTG ppenum);
    void DestroyElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsName);
    void RenameElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsOldName, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName);
    void SetElementTimes([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr pctime, IntPtr patime, IntPtr pmtime);
    void SetClass(ref Guid clsid);
    void SetStateBits(int grfStateBits, int grfMask);
    void Stat(out STG.STATSTG pstatstg, int grfStatFlag);
}

public static class Cfb
{
    [DllImport("ole32.dll")]
    static extern int StgOpenStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName,
        IStorage pstgPriority, int grfMode, IntPtr snbExclude, int reserved, out IStorage ppstgOpen);

    const int STGM_READ = 0x00000000;
    const int STGM_SHARE_EXCLUSIVE = 0x00000010;

    static byte[] ReadStream(IStorage stg, string name)
    {
        STG.IStream s;
        stg.OpenStream(name, IntPtr.Zero, STGM_READ | STGM_SHARE_EXCLUSIVE, 0, out s);
        STG.STATSTG st; s.Stat(out st, 1);
        int size = (int)st.cbSize;
        byte[] buf = new byte[size];
        IntPtr pRead = Marshal.AllocHGlobal(8);
        try { s.Read(buf, size, pRead); } finally { Marshal.FreeHGlobal(pRead); }
        Marshal.ReleaseComObject(s);
        return buf;
    }

    static List<STG.STATSTG> Enum(IStorage stg)
    {
        var list = new List<STG.STATSTG>();
        IEnumSTATSTG en;
        stg.EnumElements(0, IntPtr.Zero, 0, out en);
        var one = new STG.STATSTG[1];
        IntPtr pf = Marshal.AllocHGlobal(8);
        try {
            while (en.Next(1, one, pf) == 0 && Marshal.ReadInt32(pf) == 1)
                list.Add(one[0]);
        } finally { Marshal.FreeHGlobal(pf); }
        Marshal.ReleaseComObject(en);
        return list;
    }

    // MS-OVBA 2.4.1.3.2 decompression
    public static byte[] Decompress(byte[] c)
    {
        var o = new List<byte>();
        int pos = 0;
        if (c.Length == 0 || c[0] != 0x01) throw new Exception("bad sig byte " + (c.Length>0?c[0]:0));
        pos = 1;
        while (pos < c.Length)
        {
            int header = c[pos] | (c[pos+1] << 8);
            int chunkSize = (header & 0x0FFF) + 3;
            bool comp = (header & 0x8000) != 0;
            int chunkStart = pos;
            pos += 2;
            int chunkEnd = chunkStart + chunkSize;
            if (!comp)
            {
                for (int k = 0; k < 4096 && pos < c.Length; k++) o.Add(c[pos++]);
            }
            else
            {
                int decompChunkStart = o.Count;
                while (pos < chunkEnd && pos < c.Length)
                {
                    byte flag = c[pos++];
                    for (int bit = 0; bit < 8 && pos < chunkEnd && pos < c.Length; bit++)
                    {
                        if (((flag >> bit) & 1) == 0)
                        {
                            o.Add(c[pos++]);
                        }
                        else
                        {
                            int token = c[pos] | (c[pos+1] << 8); pos += 2;
                            int diff = o.Count - decompChunkStart;
                            int bc = 4; while ((1 << bc) < diff) bc++;
                            int lenMask = 0xFFFF >> bc;
                            int length = (token & lenMask) + 3;
                            int temp2 = 16 - bc;
                            int offset = ((token & ~lenMask) >> temp2) + 1;
                            int src = o.Count - offset;
                            for (int k = 0; k < length; k++) o.Add(o[src + k]);
                        }
                    }
                }
            }
        }
        return o.ToArray();
    }

    static string Hex(byte[] b, int off, int len)
    {
        var sb = new StringBuilder();
        for (int i = off; i < off + len && i < b.Length; i++) sb.Append(b[i].ToString("X2") + " ");
        return sb.ToString();
    }

    public static void Run(string binPath, string outPath)
    {
        var sb = new StringBuilder();
        IStorage root;
        int hr = StgOpenStorage(binPath, null, STGM_READ | STGM_SHARE_EXCLUSIVE, IntPtr.Zero, 0, out root);
        if (hr != 0) { sb.AppendLine("StgOpenStorage HR=0x" + hr.ToString("X8")); System.IO.File.WriteAllText(outPath, sb.ToString()); return; }

        sb.AppendLine("ROOT children:");
        foreach (var e in Enum(root)) sb.AppendLine(String.Format("  type={0} name={1} size={2}", e.type, e.pwcsName, e.cbSize));

        // PROJECT + PROJECTwm at root
        try {
            byte[] proj = ReadStream(root, "PROJECT");
            sb.AppendLine("=== PROJECT (" + proj.Length + " bytes) ===");
            sb.AppendLine(Encoding.ASCII.GetString(proj).Replace("\r\n","\\n\n"));
        } catch (Exception ex) { sb.AppendLine("PROJECT read err: " + ex.Message); }

        try {
            byte[] wm = ReadStream(root, "PROJECTwm");
            sb.AppendLine("=== PROJECTwm (" + wm.Length + " bytes) HEX ===");
            sb.AppendLine(Hex(wm, 0, wm.Length));
        } catch (Exception ex) { sb.AppendLine("PROJECTwm read err: " + ex.Message); }

        IStorage vba;
        root.OpenStorage("VBA", null, STGM_READ | STGM_SHARE_EXCLUSIVE, IntPtr.Zero, 0, out vba);
        sb.AppendLine("=== VBA storage children ===");
        foreach (var e in Enum(vba)) sb.AppendLine(String.Format("  type={0} name={1} size={2}", e.type, e.pwcsName, e.cbSize));

        byte[] va = ReadStream(vba, "_VBA_PROJECT");
        sb.AppendLine("=== _VBA_PROJECT (" + va.Length + " bytes) first 16 HEX ===");
        sb.AppendLine(Hex(va, 0, Math.Min(16, va.Length)));

        byte[] dirc = ReadStream(vba, "dir");
        sb.AppendLine("=== dir compressed size=" + dirc.Length + " ===");
        byte[] dir = Decompress(dirc);
        sb.AppendLine("=== dir decompressed size=" + dir.Length + " ===");

        // Parse records: id(2) size(4) data(size). Some ids have fixed layout.
        int p = 0;
        while (p + 6 <= dir.Length)
        {
            int id = dir[p] | (dir[p+1] << 8);
            uint size = (uint)(dir[p+2] | (dir[p+3]<<8) | (dir[p+4]<<16) | (dir[p+5]<<24));
            // MODULEOFFSET(0x31) size=4; records with special handling:
            // PROJECTMODULES(0x0F) size=2; MODULECOUNT... Actually treat generic but guard huge sizes.
            string extra = "";
            if (id == 0x19 || id == 0x1A || id == 0x47 || id == 0x16 || id == 0x3D || id == 0x04 || id == 0x05 || id == 0x40 || id == 0x3C)
            {
                int take = (int)Math.Min(size, 64u);
                extra = " text='" + Encoding.ASCII.GetString(dir, p+6, Math.Max(0,take)).Replace("\0","\\0") + "'";
            }
            else if (size <= 8)
            {
                extra = " val=" + Hex(dir, p+6, (int)size);
            }
            sb.AppendLine(String.Format("rec id=0x{0:X2} size={1} @ {2}{3}", id, size, p, extra));
            p += 6 + (int)size;
            if (id == 0x10) { sb.AppendLine("(terminator 0x10)"); break; }
            if (size > 100000) { sb.AppendLine("ABORT huge size"); break; }
        }
        sb.AppendLine("dir parse stopped at p=" + p);

        System.IO.File.WriteAllText(outPath, sb.ToString());
    }
}
'@

Add-Type -TypeDefinition $cs -Language CSharp
[Cfb]::Run($bin, $out)
Write-Host "WROTE $out"
