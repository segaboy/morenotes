using System;
using System.Linq;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static partial class RoundTrip
    {
        private static XElement NativeTag(int index, string name, int symbol, string color)
        {
            return new XElement(OneNs + "TagDef", new XAttribute("index", index),
                new XAttribute("name", name), new XAttribute("type", 0), new XAttribute("symbol", symbol),
                new XAttribute("fontColor", color));
        }

        private static void CheckNativeTagInterop()
        {
            var audio = NativeTag(8, "Audio Lesson", 22, "#006699");
            var otherAudio = NativeTag(2, "Audio-Lesson", 18, "#994400");
            var client = NativeTag(4, "Client Request", 3, "automatic");
            var paragraph = new XElement(OneNs + "OE", new XAttribute("selected", "all"),
                new XElement(OneNs + "Tag", new XAttribute("index", 8), new XAttribute("disabled", true)),
                new XElement(OneNs + "Tag", new XAttribute("index", 2)),
                new XElement(OneNs + "Tag", new XAttribute("index", 4), new XAttribute("completed", true)),
                Run("Transcribe the lesson."));
            var source = new XElement(OneNs + "Page", audio, otherAudio, client, new XElement(OneNs + "Outline",
                new XElement(OneNs + "OEChildren", paragraph, new XElement(OneNs + "OE", Run("Neighbor.")))));

            string copied = Commands.CopySelection(source);
            const string visible = "- [x] Transcribe the lesson. #onenote/audio-lesson #onenote/audio-lesson-2 #onenote/client-request";
            Assert(copied.StartsWith(visible + " <!--moremarkdown-tags:", StringComparison.Ordinal) &&
                copied.EndsWith("-->", StringComparison.Ordinal), "Native custom tags lost their distinct Obsidian names or checked state.");
            Assert(PageConverter.Export(source) == copied + "\n\nNeighbor.\n",
                "Whole-page export and selection copy disagreed on the custom-tagged paragraph.");

            // The destination already uses the source checkbox index for an unrelated tag.
            var existingAudio = new XElement(audio);
            existingAudio.SetAttributeValue("index", 17);
            var destination = new XElement(OneNs + "Page", existingAudio, NativeTag(4, "Archive", 13, "automatic"));
            var imported = PageConverter.Import(copied, destination);
            var tags = (from instance in imported.Descendants(OneNs + "Tag")
                        join def in imported.Elements(OneNs + "TagDef")
                        on (string)instance.Attribute("index") equals (string)def.Attribute("index")
                        select new { Instance = instance, Definition = def }).ToDictionary(t => (string)t.Definition.Attribute("name"));
            Assert(tags.Count == 3 && imported.Elements(OneNs + "TagDef").Count() == 4 &&
                (int)tags["Audio Lesson"].Definition.Attribute("index") == 17 && (bool)tags["Audio Lesson"].Instance.Attribute("disabled"),
                "Reimport must reuse the destination's matching definition and preserve disabled custom tags.");
            Assert((int)tags["Audio-Lesson"].Definition.Attribute("symbol") == 18 &&
                (string)tags["Audio-Lesson"].Definition.Attribute("fontColor") == "#994400" &&
                (int)tags["Client Request"].Definition.Attribute("symbol") == 3 && (bool)tags["Client Request"].Instance.Attribute("completed"),
                "Colliding hashtags lost their distinct symbols, colors or checkbox status.");
            Assert((string)imported.Elements(OneNs + "TagDef").Single(t => (int)t.Attribute("index") == 4).Attribute("name") == "Archive",
                "A source tag index overwrote an unrelated destination tag definition.");

            string userEdited = copied.Replace("- [x]", "- [ ]").Replace(" #onenote/audio-lesson-2", "");
            var edited = PageConverter.Import(userEdited, destination);
            Assert(!edited.Elements(OneNs + "TagDef").Any(t => (string)t.Attribute("name") == "Audio-Lesson") &&
                edited.Descendants(OneNs + "Tag").Count() == 2, "Removing a visible Obsidian tag should remove just that tag on reimport.");
            var clientIndex = (string)edited.Elements(OneNs + "TagDef").Single(t => (string)t.Attribute("name") == "Client Request").Attribute("index");
            Assert((bool?)edited.Descendants(OneNs + "Tag").Single(t => (string)t.Attribute("index") == clientIndex).Attribute("completed") == false,
                "An unchecked custom checkbox in Obsidian came back checked in OneNote.");

            paragraph.SetAttributeValue("selected", "partial");
            paragraph.Element(OneNs + "T").ReplaceWith(Run("Transcribe the "), new XElement(OneNs + "T", new XAttribute("selected", "all"), "lesson."));
            Assert(Commands.CopySelection(source) == "lesson.", "Selecting part of a tagged sentence copied tags for the whole paragraph.");
            Console.WriteLine("PASS native custom tags through selected copy, page export, reimport and Obsidian edits.");
        }
    }
}
