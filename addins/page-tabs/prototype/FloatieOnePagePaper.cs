using System;
using System.Drawing;
using System.IO;
using System.Text;

// Reads only the ObjectSpaceObjectPropSet of an identified jcidPageNode.
// MS-ONESTORE 2.6 describes the streams, property types and optional alignment.
internal sealed class FloatieOnePagePaper
{
    private const uint PageColorId = 0x14001D2A;
    private const uint HasContextStream = 0x40000000;
    private const uint NoSpaceStream = 0x80000000;
    private readonly BinaryReader input;
    private readonly long end;
    private readonly uint[] references = new uint[3]; // OIDs, OSIDs and ContextIDs
    private int setsRead;
    private bool foundColor;
    private Color paper;

    private FloatieOnePagePaper(BinaryReader input, long end)
    {
        this.input = input;
        this.end = end;
    }

    internal static bool TryRead(Stream stream, long offset, long length, out Color paper)
    {
        paper = Color.Empty;
        if (stream == null || !stream.CanSeek || !stream.CanRead || offset < 0 || length < 6)
            return false;
        try
        {
            if (offset > stream.Length - length) return false;
            stream.Position = offset;
            using (var reader = new BinaryReader(stream, Encoding.UTF8, true))
            {
                var node = new FloatieOnePagePaper(reader, offset + length);
                node.ReadStreams();
                node.ReadSet(0);
                if (node.references[0] != 0 || node.references[1] != 0 || node.references[2] != 0) return false;
                long padding = node.end - stream.Position;
                if (padding > 7 || (padding != 0 && length % 8 != 0)) return false;
                while (stream.Position < node.end)
                    if (reader.ReadByte() != 0) return false;
                paper = node.paper;
                return true;
            }
        }
        catch (InvalidDataException) { return false; }
        catch (IOException) { return false; }
    }

    private void Require(long count)
    {
        if (count > end - input.BaseStream.Position) throw new InvalidDataException();
    }

    private uint UInt32()
    {
        Require(4);
        return input.ReadUInt32();
    }

    private void Skip(long count)
    {
        Require(count);
        input.BaseStream.Position += count;
    }

    private uint ReadStream(int index)
    {
        uint header = UInt32();
        references[index] = header & 0x00FFFFFF;
        Skip(4L * references[index]);
        return header;
    }

    private void ReadStreams()
    {
        uint objects = ReadStream(0);
        if ((objects & NoSpaceStream) != 0)
        {
            if ((objects & HasContextStream) != 0) throw new InvalidDataException();
            return;
        }
        uint spaces = ReadStream(1);
        if ((spaces & NoSpaceStream) != 0 || ((spaces ^ objects) & HasContextStream) != 0)
            throw new InvalidDataException();
        if ((spaces & HasContextStream) != 0 && (ReadStream(2) & (NoSpaceStream | HasContextStream)) != 0)
            throw new InvalidDataException();
    }

    private void ReadSet(int depth)
    {
        // Page settings are shallow. Bound recursion and work for unrecognized or damaged exports.
        if (depth > 32 || ++setsRead > 65536) throw new InvalidDataException();
        Require(2);
        int count = input.ReadUInt16();
        Require(4L * count);
        var ids = new uint[count];
        for (int i = 0; i < count; i++) ids[i] = input.ReadUInt32();
        foreach (uint id in ids)
        {
            if (depth == 0 && (id & 0x03FFFFFF) == (PageColorId & 0x03FFFFFF))
            {
                if (id != PageColorId || foundColor) throw new InvalidDataException();
                foundColor = true;
                uint value = UInt32();
                // Desktop OneNote exports RGB paper with both 00 and FE as the
                // fourth byte. FF is automatic, independent of the low RGB bytes.
                switch (value >> 24)
                {
                    case 0:
                    case 0xFE:
                        paper = Color.FromArgb((byte)value, (byte)(value >> 8), (byte)(value >> 16));
                        break;
                    case 0xFF: break;
                    default: throw new InvalidDataException();
                }
            }
            else ReadValue(id, depth);
        }
    }

    private void ReadValue(uint id, int depth)
    {
        int type = (int)((id >> 26) & 0x1F);
        if (type != 2 && (id & 0x80000000) != 0) throw new InvalidDataException();
        switch (type)
        {
            case 1: case 2: return; // NoData and Bool have no inline bytes.
            case 3: case 4: case 5: case 6:
                Skip(1 << (type - 3));
                return;
            case 7:
                Skip(UInt32());
                return;
            case 8: case 9: case 10: case 11: case 12: case 13:
                int stream = (type - 8) / 2;
                uint count = type % 2 == 0 ? 1U : UInt32();
                if (count > references[stream]) throw new InvalidDataException();
                references[stream] -= count;
                return;
            case 0x10:
                uint items = UInt32();
                if (items == 0) return;
                if (((UInt32() >> 26) & 0x1F) != 0x11) throw new InvalidDataException();
                Require(2L * items);
                for (uint i = 0; i < items; i++) ReadSet(depth + 1);
                return;
            case 0x11:
                ReadSet(depth + 1);
                return;
            default: throw new InvalidDataException();
        }
    }
}
