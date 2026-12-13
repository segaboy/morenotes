using System;
using System.Drawing;
using System.IO;

// Build the parts of a single-page .one export consumed by the paper reader. Separate
// section and page object spaces, their committed lists, and the blobs are deliberately
// discontiguous. A file-wide search for the property would find the section's decoy first.
internal static class FloatieOneStoreTests
{
    private const int Root = 0x400, Section = 0x500, Page = 0x800, Log = 0xb00;
    private const int SectionData = 0xc00, PageData = 0xc40, OrphanData = 0xc80;
    private const int ListLength = 0x100, PropertyLength = 24;
    private const uint PageJcid = 0x0006000b;
    private static readonly Guid Seed = new Guid("7cf0899f-e5df-4964-8dd2-990135675311");

    internal static byte[] PageExport(Color color)
    {
        var bytes = new byte[0xd00];
        using (var writer = new BinaryWriter(new MemoryStream(bytes)))
        {
            var stream = writer.BaseStream;
            writer.Write(new Guid("7b5c52e4-d88c-4da7-aeb1-5378d02996d3").ToByteArray());
            writer.Write(Seed.ToByteArray());
            stream.Position = 0x30;
            writer.Write(new Guid("109add3f-911b-49f5-a5d0-1791edc8aed8").ToByteArray());
            for (int i = 0; i < 4; i++) writer.Write(42);
            stream.Position = 0x58; writer.Write(UInt32.MaxValue);
            stream.Position = 0x60; writer.Write(1); // One committed transaction.
            stream.Position = 0x70; writer.Write(UInt32.MaxValue);
            stream.Position = 0xa0; Reference(writer, Log, 8 * 8 + 12);
            Reference(writer, Root, ListLength);
            Reference(writer, -1, 0);
            writer.Write((long)bytes.Length);

            WriteProperties(writer, SectionData, Color.FromArgb(117, 21, 193));
            WriteProperties(writer, OrphanData, Color.OrangeRed);
            WriteProperties(writer, PageData, color);

            BeginList(writer, Root);
            ListReference(writer, 0x008, Section, Section);
            ListReference(writer, 0x008, Page, Page);
            ExtendedNode(writer, 0x004, Section);
            WriteSpace(writer, Section, SectionData, 0x00060007);
            WriteSpace(writer, Page, PageData, PageJcid);

            stream.Position = Log;
            foreach (int count in new[] { 3, 2, 6, 7, 2, 6, 7 })
            {
                int index = (int)(stream.Position - Log) / 8;
                writer.Write(0x10 + index);
                writer.Write(count);
            }
            writer.Write(1); writer.Write(0);
            Reference(writer, -1, 0);
        }
        return bytes;
    }

    internal static byte[] TaggedPageExport(Color color, byte tag)
    {
        var bytes = PageExport(color);
        bytes[PageData + 21] = tag; // Fourth byte of this fixture's page color, after the RGB bytes.
        return bytes;
    }

    private static void WriteProperties(BinaryWriter writer, int position, Color color)
    {
        writer.BaseStream.Position = position;
        writer.Write(0x80000000u); // No OIDs, OSIDs or contexts.
        writer.Write((ushort)2);
        writer.Write(0x14001c8bu); // PageSize, whose four data bytes precede the paper.
        writer.Write(0x14001d2au);
        writer.Write(0);
        writer.Write(color.R); writer.Write(color.G); writer.Write(color.B);
        writer.Write(color.IsEmpty ? (byte)255 : (byte)0);
        // Remaining bytes pad this ObjectSpaceObjectPropSet to an eight-byte boundary.
    }

    private static void Reference(BinaryWriter writer, long offset, int length)
    {
        writer.Write(offset);
        writer.Write(length);
    }

    private static void ExtendedId(BinaryWriter writer, int id)
    {
        writer.Write(id == 0 ? Guid.Empty.ToByteArray() : Seed.ToByteArray());
        writer.Write(id);
    }

    private static void Node(BinaryWriter writer, int id, int dataSize, int baseType = 0)
    {
        writer.Write(0x80000000u | (uint)(baseType << 27 | (4 + dataSize) << 10 | id));
    }

    private static void ExtendedNode(BinaryWriter writer, int nodeId, int id)
    {
        Node(writer, nodeId, 20);
        ExtendedId(writer, id);
    }

    private static void BeginList(BinaryWriter writer, int offset, int list = 0, int sequence = 0)
    {
        writer.BaseStream.Position = offset + ListLength - 20;
        Reference(writer, -1, 0);
        writer.Write(0x8bc215c38233ba4bul);
        writer.BaseStream.Position = offset;
        writer.Write(0xa4567ab1f5f7f4c4ul);
        writer.Write(list == 0 ? 0x10 + (offset - Root) / ListLength : list);
        writer.Write(sequence);
    }

    private static void ListReference(BinaryWriter writer, int nodeId, int offset, int id = 0)
    {
        Node(writer, nodeId, id == 0 ? 12 : 32, 2);
        Reference(writer, offset, ListLength);
        if (id != 0) ExtendedId(writer, id);
    }

    private static void WriteSpace(BinaryWriter writer, int space, int data, uint jcid)
    {
        int revision = space + ListLength, group = revision + ListLength;
        BeginList(writer, space);
        ExtendedNode(writer, 0x00c, space);
        ListReference(writer, 0x010, revision);

        BeginList(writer, revision);
        Node(writer, 0x014, 24); ExtendedId(writer, space); writer.Write(0);
        Node(writer, 0x01e, 46); ExtendedId(writer, revision); ExtendedId(writer, 0);
        writer.Write(1); writer.Write((ushort)0); // Current revision, unencrypted.
        ListReference(writer, 0x0b0, group, group);
        Node(writer, 0x084, 24, 1); Reference(writer, -1, 0); writer.Write(new byte[12]);
        Node(writer, 0x05a, 24); ExtendedId(writer, 1); writer.Write(1);
        Node(writer, 0x01c, 0);

        WriteGroup(writer, group, data, jcid);
    }

    private static void WriteGroup(BinaryWriter writer, int group, int data, uint jcid)
    {
        BeginList(writer, group);
        ExtendedNode(writer, 0x0b4, group);
        Node(writer, 0x022, 0);
        Node(writer, 0x024, 20); writer.Write(0); writer.Write(Seed.ToByteArray());
        Node(writer, 0x028, 0);
        ExtendedNode(writer, 0x08c, group + 1);
        // ObjectDeclaration2RefCountFND with 16-bit offset and 8-bit count, both in units of 8.
        writer.Write(0x8d0044a4u); writer.Write((ushort)(data / 8)); writer.Write((byte)(PropertyLength / 8));
        writer.Write(1u); writer.Write(jcid); writer.Write((byte)0); writer.Write((byte)1);
        Node(writer, 0x0b8, 0);
    }

    private static byte[] AddRevision(byte[] file, bool inherits, bool replaces, Color paper)
    {
        // A second committed manifest starts in a continuation fragment of the page
        // revision list. Its chunk terminator does not count towards the transaction size.
        const int continuation = 0xd00, newGroup = 0xe00, newLog = 0x1000;
        int revision = Page + ListLength;
        Array.Resize(ref file, newLog + 1024);
        using (var writer = new BinaryWriter(new MemoryStream(file)))
        {
            var stream = writer.BaseStream;
            // The first manifest consists of ListStart and five nodes. Locate its end by
            // the node lengths, so the fixture does not depend on padding at either end.
            int end = revision + 16;
            for (int i = 0; i < 6; i++) end += (int)((BitConverter.ToUInt32(file, end) >> 10) & 0x1fff);
            stream.Position = end;
            Node(writer, 0x0ff, 0);
            stream.Position = revision + ListLength - 20;
            Reference(writer, continuation, ListLength);

            const int revisionList = 0x15;
            BeginList(writer, continuation, revisionList, 1);
            Node(writer, 0x01e, 46); ExtendedId(writer, continuation); ExtendedId(writer, inherits ? revision : 0);
            writer.Write(1); writer.Write((ushort)0);
            if (replaces)
            {
                ListReference(writer, 0x0b0, newGroup, newGroup);
                Node(writer, 0x084, 24, 1); Reference(writer, -1, 0); writer.Write(new byte[12]);
            }
            Node(writer, 0x01c, 0);
            if (replaces)
            {
                WriteProperties(writer, OrphanData, paper);
                WriteGroup(writer, newGroup, OrphanData, PageJcid);
            }

            // A full-size transaction fragment is padded after its final sentinel.
            stream.Position = newLog; writer.Write(file, Log, 7 * 8);
            if (replaces) { writer.Write(0x1a); writer.Write(7); }
            writer.Write(1); writer.Write(0);
            writer.Write(revisionList); writer.Write(6 + (replaces ? 4 : 2));
            writer.Write(1); writer.Write(0);
            writer.Write(new byte[] { 0xde, 0xad, 0xbe, 0xef });
            stream.Position = 0x60; writer.Write(2);
            stream.Position = 0xa0; Reference(writer, newLog, 1024);
            stream.Position = 0xc4; writer.Write((long)file.Length);
        }
        return file;
    }

    private static byte[] SplitTransactionLog(byte[] file)
    {
        // Office puts the link immediately after the last complete 8-byte entry.
        // A chunk whose byte capacity is divisible by eight has four unused bytes at its end.
        const int continuation = 0xd00, firstLength = 48, entryBytes = 32;
        Array.Resize(ref file, continuation + 48);
        Buffer.BlockCopy(file, Log + entryBytes, file, continuation, entryBytes);
        using (var writer = new BinaryWriter(new MemoryStream(file)))
        {
            writer.BaseStream.Position = Log + entryBytes;
            Reference(writer, continuation, 48);
            writer.Write(0x12345678);
            writer.BaseStream.Position = continuation + entryBytes;
            Reference(writer, -1, 0);
            writer.BaseStream.Position = 0xa0; Reference(writer, Log, firstLength);
            writer.BaseStream.Position = 0xc4; writer.Write((long)file.Length);
        }
        return file;
    }

    private static void Verify(byte[] file, bool readable, Color expected, string label)
    {
        using (var stream = new MemoryStream(file, false))
        {
            Color paper;
            if (FloatieOneStore.TryRead(stream, out paper) != readable || paper.ToArgb() != expected.ToArgb())
                throw new InvalidOperationException("Native Floatie paper: " + label);
        }
    }

    internal static void Run()
    {
        foreach (var color in new[] { Color.FromArgb(39, 201, 82), Color.White, Color.Black, Color.Empty })
            Verify(PageExport(color), true, color, "authored RGB and automatic paper must keep distinct values");
        var accent = Color.FromArgb(12, 192, 87);
        Verify(TaggedPageExport(accent, 0xFE), true, accent, "FE paper lost its RGB channels");
        Verify(TaggedPageExport(accent, 0xFF), true, Color.Empty, "automatic paper inherited the low RGB bytes");
        Verify(TaggedPageExport(accent, 0xFD), false, Color.Empty, "an unknown paper marker was accepted");

        var missing = PageExport(Color.Crimson);
        // Change only the paper property ID to a different 4-byte page property. The
        // brightly colored section and the unreferenced property set remain in the file.
        Buffer.BlockCopy(BitConverter.GetBytes(0x14001c01), 0, missing, PageData + 10, 4);
        Verify(missing, true, Color.Empty, "a missing page property inherited a color from another object");

        var malformed = PageExport(Color.Crimson);
        malformed[PageData + 4] = 64; // More property IDs than fit in the declared blob.
        Verify(malformed, false, Color.Empty, "a truncated property table read into another blob");

        var badFooter = PageExport(Color.Crimson);
        badFooter[Page + 2 * ListLength + ListLength - 1] ^= 255;
        Verify(badFooter, false, Color.Empty, "a damaged nested list supplied a paper color");

        var truncated = PageExport(Color.Crimson);
        Array.Resize(ref truncated, PageData + 5);
        Verify(truncated, false, Color.Empty, "an out-of-range blob supplied a paper color");
        var earlier = Color.FromArgb(17, 123, 43);
        Verify(SplitTransactionLog(PageExport(earlier)), true, earlier,
            "transaction-fragment padding was mistaken for a link to another fragment");
        Verify(AddRevision(PageExport(earlier), true, false, Color.Empty), true, earlier,
            "an edit lost the paper inherited from its dependency");
        Verify(AddRevision(PageExport(earlier), true, true, Color.Empty), true, Color.Empty,
            "a page's earlier revision overrode its current automatic paper");
        Verify(AddRevision(PageExport(earlier), false, true, Color.DarkOrchid), true, Color.DarkOrchid,
            "an unrelated old revision supplied the current page's color");
        Console.WriteLine("PASS inactive native Floatie paper: rooted page data, RGB order, white, black, automatic and malformed exports.");
    }
}
