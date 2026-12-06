using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace MoreMarkdown
{
    internal static class DiagramBridge
    {
        const int SourceLimit = 256 * 1024;
        static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);
        static readonly byte[] PngSignature = { 137, 80, 78, 71, 13, 10, 26, 10 };
        // Uncompressed international PNG text: keyword, flag, method, language, translated keyword.
        static readonly byte[] TextPrefix = Encoding.ASCII.GetBytes("mermaid\0\0\0\0\0");
        static readonly byte[] TextChunk = Encoding.ASCII.GetBytes("iTXt");

        internal static byte[] Render(string source)
        {
            if (String.IsNullOrWhiteSpace(source)) throw new ArgumentException("Empty Mermaid diagram.");
            byte[] text = Utf8.GetBytes(source);
            if (text.Length > SourceLimit) throw new ArgumentException("Mermaid source exceeds 256 KiB.");
            string folder = Path.GetDirectoryName(typeof(DiagramBridge).Assembly.Location);
            string worker = Path.Combine(folder, "renderer", "render.cjs");
            if (!File.Exists(worker))
                throw new FileNotFoundException("The MoreMarkdown diagram renderer is missing.", worker);
            var start = new ProcessStartInfo(FindNode(folder), "\"" + worker + "\"");
            start.UseShellExecute = false;
            start.CreateNoWindow = true;
            start.RedirectStandardInput = true;
            start.RedirectStandardOutput = true;
            start.RedirectStandardError = true;
            start.EnvironmentVariables.Remove("NODE_OPTIONS");
            using (var process = Process.Start(start))
            using (var output = new MemoryStream())
            {
                var pngRead = process.StandardOutput.BaseStream.CopyToAsync(output);
                var errorRead = process.StandardError.ReadToEndAsync();
                var inputWrite = process.StandardInput.BaseStream.WriteAsync(text, 0, text.Length);
                if (!inputWrite.Wait(15000)) { process.Kill(); throw new TimeoutException("The diagram renderer timed out."); }
                process.StandardInput.Close();
                if (!process.WaitForExit(30000)) { process.Kill(); throw new TimeoutException("The diagram renderer timed out."); }
                pngRead.GetAwaiter().GetResult();
                string error = errorRead.GetAwaiter().GetResult().Trim();
                if (process.ExitCode != 0) throw new InvalidOperationException("Mermaid could not render this diagram. " + error);
                return EmbedSource(output.ToArray(), text);
            }
        }

        static string FindNode(string folder)
        {
            string[] directories = {
                folder, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "nodejs"),
                Path.Combine(Environment.GetEnvironmentVariable("ProgramW6432") ?? folder, "nodejs")
            };
            foreach (string directory in directories)
            {
                string exe = Path.Combine(directory, "node.exe");
                if (File.Exists(exe)) return exe;
            }
            throw new FileNotFoundException("Install Node.js 20 or newer, or place node.exe beside MoreMarkdown.dll.");
        }

        static byte[] EmbedSource(byte[] png, byte[] source)
        {
            // Insert immediately before IEND without decoding or recompressing the pixels.
            int last = png.Length - 12;
            if (last < 8 || !Matches(png, 0, PngSignature) || ReadUInt(png, last + 4) != 0x49454E44)
                throw new InvalidDataException("The diagram renderer returned an invalid PNG.");
            using (var file = new MemoryStream())
            {
                file.Write(png, 0, last);
                WriteUInt(file, (uint)(TextPrefix.Length + source.Length));
                int crcStart = (int)file.Position;
                file.Write(TextChunk, 0, TextChunk.Length);
                file.Write(TextPrefix, 0, TextPrefix.Length);
                file.Write(source, 0, source.Length);
                WriteUInt(file, Crc(file.GetBuffer(), crcStart, (int)file.Position - crcStart));
                file.Write(png, last, 12);
                return file.ToArray();
            }
        }

        internal static string ReadSource(byte[] png)
        {
            if (png == null || !Matches(png, 0, PngSignature)) return null;
            for (int pos = 8; pos <= png.Length - 12;)
            {
                uint count = ReadUInt(png, pos);
                if (count > png.Length - pos - 12) return null;
                int length = (int)count;
                int data = pos + 8;
                if (length >= TextPrefix.Length && length <= SourceLimit + TextPrefix.Length &&
                    Matches(png, pos + 4, TextChunk) && Matches(png, data, TextPrefix) &&
                    Crc(png, pos + 4, 4 + length) == ReadUInt(png, data + length))
                {
                    try { return Utf8.GetString(png, data + TextPrefix.Length, length - TextPrefix.Length); }
                    catch (DecoderFallbackException) { return null; }
                }
                pos += 12 + length;
            }
            return null;
        }

        static bool Matches(byte[] bytes, int offset, byte[] expected)
        {
            if (offset < 0 || offset > bytes.Length - expected.Length) return false;
            for (int i = 0; i < expected.Length; i++) if (bytes[offset + i] != expected[i]) return false;
            return true;
        }

        static uint ReadUInt(byte[] bytes, int offset)
        {
            return (uint)bytes[offset] << 24 | (uint)bytes[offset + 1] << 16 |
                   (uint)bytes[offset + 2] << 8 | bytes[offset + 3];
        }

        static void WriteUInt(Stream stream, uint value)
        {
            for (int shift = 24; shift >= 0; shift -= 8) stream.WriteByte((byte)(value >> shift));
        }

        static uint Crc(byte[] data, int offset, int length)
        {
            uint crc = UInt32.MaxValue;
            for (int i = offset; i < offset + length; i++)
            {
                crc ^= data[i];
                for (int bit = 0; bit < 8; bit++)
                    crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320U : crc >> 1;
            }
            return ~crc;
        }
    }
}
