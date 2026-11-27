using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;

// Reads only a section freshly published by OneNote for one requested page.
// MS-ONESTORE 2.3/2.4: follow committed file nodes from the root. Attachments,
// transaction padding, old revision lists and version-history contexts are not page data.
internal sealed class FloatieOneStore
{
    private static readonly Guid Section = new Guid("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3");
    private static readonly string NilId = Convert.ToBase64String(new byte[20]);
    private readonly BinaryReader input;
    private readonly Stream file;
    private readonly Dictionary<uint, uint> nodeCounts = new Dictionary<uint, uint>();
    private readonly HashSet<long> visited = new HashSet<long>();
    private int budget = 500000;
    private Chunk page;

    private struct Chunk
    {
        internal long Offset, Length;
        internal Chunk(long offset, long length) { Offset = offset; Length = length; }
    }

    private sealed class Revision
    {
        internal readonly List<Chunk> Groups = new List<Chunk>();
        internal Revision Parent;
        internal bool Encrypted;
    }

    private FloatieOneStore(Stream file)
    {
        this.file = file;
        input = new BinaryReader(file, System.Text.Encoding.UTF8, true);
    }

    internal static bool TryRead(Stream file, out Color paper)
    {
        paper = Color.Empty;
        if (file == null || !file.CanRead || !file.CanSeek || file.Length < 1024) return false;
        var store = new FloatieOneStore(file);
        try
        {
            file.Position = 0;
            if (new Guid(store.input.ReadBytes(16)) != Section) return false;
            file.Position = 0x4C; // ffvOldestCodeThatMayReadThisFile for a modern .one section.
            if (store.input.ReadUInt32() != 0x2A) return false;
            store.ReadTransactionLog();
            file.Position = 0xAC;
            var root = store.ReadChunk(0, 0);
            store.Visit(root, delegate(int id, uint header, long end) {
                if (id == 0x008) store.ReadSpace(store.NodeReference(header, end, 2));
            });
            return store.page.Length != 0 &&
                FloatieOnePagePaper.TryRead(file, store.page.Offset, store.page.Length, out paper);
        }
        catch (InvalidDataException) { return false; }
        catch (IOException) { return false; }
        catch (OverflowException) { return false; }
        finally { store.input.Dispose(); }
    }

    private void ReadSpace(Chunk space)
    {
        Chunk revisions = new Chunk();
        Visit(space, delegate(int id, uint header, long end) {
            // MS-ONESTORE 2.1.10: only the last revision list of a space applies.
            if (id == 0x010) revisions = NodeReference(header, end, 2);
        });
        Require(revisions.Length != 0);
        var byId = new Dictionary<string, Revision>();
        Revision current = null, active = null;
        Visit(revisions, delegate(int id, uint header, long end) {
            if (id == 0x01E || id == 0x01F)
            {
                Require(current == null && end - file.Position >= (id == 0x01E ? 46 : 66));
                string rid = ExtendedId();
                string dependency = ExtendedId();
                uint role = input.ReadUInt32();
                ushort encoding = input.ReadUInt16();
                bool defaultContext = id != 0x01F || ExtendedId() == NilId;
                Require(rid != NilId && !byId.ContainsKey(rid));
                current = new Revision { Encrypted = encoding != 0 };
                if (dependency != NilId) Require(byId.TryGetValue(dependency, out current.Parent));
                byId.Add(rid, current);
                if (role == 1 && defaultContext) active = current;
            }
            else if (id == 0x01C)
            {
                Require(current != null);
                current = null;
            }
            else if (id == 0x0B0)
            {
                Require(current != null);
                current.Groups.Add(NodeReference(header, end, 2));
            }
            else if (id == 0x05C || id == 0x05D)
            {
                Require(end - file.Position >= (id == 0x05C ? 24 : 44));
                string rid = ExtendedId();
                uint role = input.ReadUInt32();
                bool defaultContext = id == 0x05C || ExtendedId() == NilId;
                if (role == 1 && defaultContext) Require(byId.TryGetValue(rid, out active));
            }
        });
        Require(current == null);
        // A revision inherits every object it does not redeclare. Walk only the
        // selected revision's explicit dependency chain, newest to oldest. Modern
        // object declarations carry the class and the complete replacement property set.
        for (; active != null; active = active.Parent)
        {
            Require(!active.Encrypted);
            Chunk candidate = new Chunk();
            foreach (var group in active.Groups)
                Visit(group, delegate(int id, uint header, long end) {
                    if (id != 0x0A4 && id != 0x0A5 && id != 0x0C4 && id != 0x0C5) return;
                    var data = NodeReference(header, end, 1);
                    Require(end - file.Position >= 10); // ObjectDeclaration2Body and reference count.
                    input.ReadUInt32(); // OID local to this object group.
                    if (input.ReadUInt32() != 0x0006000B) return;
                    Require(candidate.Length == 0);
                    candidate = data;
                });
            if (candidate.Length == 0) continue;
            Require(page.Length == 0); // A section with two live pages is ambiguous.
            page = candidate;
            return;
        }
    }

    private string ExtendedId() { return Convert.ToBase64String(input.ReadBytes(20)); }

    // The transaction log, not the fragment capacity, determines where real nodes end.
    private void ReadTransactionLog()
    {
        file.Position = 0x60;
        uint transactions = input.ReadUInt32();
        Require(transactions != 0);
        file.Position = 0xA0;
        var log = ReadChunk(0, 0);
        while (transactions != 0)
        {
            Require(log.Length >= 20 && visited.Add(log.Offset));
            file.Position = log.Offset;
            long end = log.Offset + log.Length - 12;
            while (file.Position + 8 <= end)
            {
                Require(--budget >= 0);
                uint list = input.ReadUInt32(), size = input.ReadUInt32();
                if (list == 1)
                {
                    if (--transactions == 0) return;
                }
                else
                {
                    Require(list >= 16 && size <= 500000);
                    nodeCounts[list] = size;
                }
            }
            // The next reference immediately follows the last whole 8-byte entry.
            // Office uses 1024-byte fragments with four unused bytes after it.
            log = ReadChunk(0, 0);
        }
    }

    // Callback starts at the node body and may seek freely. Every next read restores
    // its own position, including across nested object-space and revision-list visits.
    private void Visit(Chunk fragment, Action<int, uint, long> node)
    {
        uint list = 0, sequence = 0, remaining = 0;
        for (;;)
        {
            Require(fragment.Length >= 36 && visited.Add(fragment.Offset) && --budget >= 0);
            file.Position = fragment.Offset;
            Require(input.ReadUInt64() == 0xA4567AB1F5F7F4C4UL);
            uint listId = input.ReadUInt32();
            Require(input.ReadUInt32() == sequence);
            if (sequence++ == 0)
            {
                list = listId;
                Require(nodeCounts.TryGetValue(list, out remaining));
            }
            Require(listId == list);
            long footer = fragment.Offset + fragment.Length - 20;
            file.Position = footer + 12;
            Require(input.ReadUInt64() == 0x8BC215C38233BA4BUL);
            long offset = fragment.Offset + 16;
            while (remaining != 0 && offset + 4 <= footer)
            {
                Require(--budget >= 0);
                file.Position = offset;
                uint header = input.ReadUInt32();
                int id = (int)(header & 0x3ff);
                int size = (int)((header >> 10) & 0x1fff);
                Require(size >= 4 && size <= footer - offset);
                offset += size;
                if (id == 0x0FF) break;
                remaining--;
                node(id, header, offset);
            }
            if (remaining == 0) return;
            file.Position = footer;
            fragment = ReadChunk(0, 0);
        }
    }

    private Chunk NodeReference(uint header, long end, uint requiredType)
    {
        Require(((header >> 27) & 15) == requiredType);
        var result = ReadChunk((header >> 23) & 3, (header >> 25) & 3);
        Require(file.Position <= end);
        return result;
    }

    private Chunk ReadChunk(uint pointerFormat, uint sizeFormat)
    {
        long offset, length;
        switch (pointerFormat)
        {
            case 0: offset = checked((long)input.ReadUInt64()); break;
            case 1: offset = input.ReadUInt32(); break;
            case 2: offset = (long)input.ReadUInt16() * 8; break;
            default: offset = (long)input.ReadUInt32() * 8; break;
        }
        switch (sizeFormat)
        {
            case 0: length = input.ReadUInt32(); break;
            case 1: length = checked((long)input.ReadUInt64()); break;
            case 2: length = (long)input.ReadByte() * 8; break;
            default: length = (long)input.ReadUInt16() * 8; break;
        }
        Require(offset >= 1024 && length > 0 && offset <= file.Length && length <= file.Length - offset);
        return new Chunk(offset, length);
    }

    private static void Require(bool valid)
    {
        if (!valid) throw new InvalidDataException("Unsupported OneNote page export.");
    }
}
