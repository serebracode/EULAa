using OpenMcdf;
namespace vbamc.Vba;

// A source-built empty designer. Runtime controls are created by our own Initialize code.
// MS-OVBA 2.2.10 / 2.3.5; MS-OFORMS 2.2.10.1 / 2.2.10.6.
public static class FormDesignerStorage
{
    public static void WriteTo(RootStorage root, string name)
    {
        var storage = root.CreateStorage(name);
        void Put(string id, byte[] value) { using var s = storage.CreateStream(id); s.Write(value, 0, value.Length); }
        var frame = $"VERSION 5.00\r\nBegin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {name}\r\n   Caption = \"License Builder\"\r\n   ClientHeight = 9600\r\n   ClientWidth = 7200\r\n   StartUpPosition = 1\r\nEnd\r\n";
        Put("\u0003VBFrame", VbaEncodings.Default.GetBytes(frame));
        using var form = new MemoryStream();
        using (var w = new BinaryWriter(form, System.Text.Encoding.UTF8, true))
        {
            w.Write((byte)0); w.Write((byte)4); w.Write((ushort)24);
            w.Write((uint)0x00000C08); // NextAvailableID, DisplayedSize, LogicalSize.
            w.Write((uint)1);
            w.Write((int)16933); w.Write((int)22578); // HIMETRIC, 480 x 640pt.
            w.Write((int)16933); w.Write((int)22578);
            w.Write((ushort)0); // No embedded control classes.
            w.Write((uint)0); w.Write((uint)0); // No sites / site bytes.
        }
        Put("f", form.ToArray()); Put("o", []);
        using var comp = new MemoryStream();
        using (var w = new BinaryWriter(comp, System.Text.Encoding.UTF8, true))
        {
            w.Write((uint)0xFFFE0001); w.Write((uint)0x00000A03); w.Write(uint.MaxValue);
            w.Write(new byte[16]);
            void Ansi(string value) { var b = System.Text.Encoding.ASCII.GetBytes(value + "\0"); w.Write(b.Length); w.Write(b); }
            Ansi("Microsoft Forms 2.0 Form"); Ansi("Embedded Object"); w.Write((uint)0);
            w.Write((uint)0x71B239F4); w.Write((uint)0); w.Write((uint)0); w.Write((uint)0);
        }
        Put("\u0001CompObj", comp.ToArray());
    }
}
