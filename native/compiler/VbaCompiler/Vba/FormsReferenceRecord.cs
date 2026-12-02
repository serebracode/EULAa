// Microsoft Forms reference: MS-OVBA 2.3.4.2.2.3 and 2.3.4.2.2.4.
namespace vbamc.Vba;

public sealed class FormsReferenceRecord : ReferenceRecord
{
    public FormsReferenceRecord() : base(ReferenceRecordType.Original) { ReferenceName = "MSForms"; }
    private static void Sized(BinaryWriter writer, string value)
    {
        var bytes = VbaEncodings.Default.GetBytes(value);
        writer.Write(bytes.Length); writer.Write(bytes);
    }
    protected override void WriteInternalTo(BinaryWriter writer)
    {
        writer.Write((ushort)0x0033);
        // Host-resolved library identifiers avoid a build machine's absolute DLL/cache paths.
        Sized(writer, @"*\H{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#Forms#Microsoft Forms 2.0 Object Library");
        var twiddled = @"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##";
        writer.Write((ushort)0x002F);
        writer.Write(10 + VbaEncodings.Default.GetByteCount(twiddled));
        Sized(writer, twiddled); writer.Write((uint)0); writer.Write((ushort)0);
        // Optional extended REFERENCENAME omitted; the enclosing name applies.
        var extended = @"*\H{F499097D-AFAE-4E44-BF0E-22D06912836C}#2.0#0#MSForms.exd#Microsoft Forms 2.0 Object Library";
        writer.Write((ushort)0x0030);
        writer.Write(30 + VbaEncodings.Default.GetByteCount(extended));
        Sized(writer, extended); writer.Write((uint)0); writer.Write((ushort)0);
        writer.Write(new Guid("0D452EE1-E08F-101A-852E-02608C4D0BB4").ToByteArray());
        writer.Write((uint)1);
    }
}
