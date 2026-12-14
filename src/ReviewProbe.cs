using System;
using System.Collections.Generic;
using System.Xml;
using System.Xml.Linq;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // CanHandle runs on the host's matching path. Stop at the first actual change
    // and don't touch comments.xml until the story contains a comment anchor.
    internal sealed class ReviewProbe
    {
        private readonly Package package;
        private readonly HashSet<string> headers = new HashSet<string>(StringComparer.Ordinal);
        private HashSet<string> commentIds;

        private ReviewProbe(Package package) { this.package = package; }

        internal static bool HasReviews(string path)
        {
            using (var package = new Package(path)) return HasReviews(package);
        }

        internal static bool HasReviews(Package package)
        {
            var probe = new ReviewProbe(package);
            if (probe.Scan(Package.MainPart)) return true;
            foreach (string part in package.RelatedStories(probe.headers))
                if (probe.Scan(part)) return true;
            return false;
        }

        private bool HasComment(string id)
        {
            if (string.IsNullOrEmpty(id)) return false;
            if (commentIds != null) return commentIds.Contains(id);
            commentIds = new HashSet<string>(StringComparer.Ordinal);
            using (var reader = package.Reader("word/comments.xml"))
            {
                if (reader == null) return false;
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1 ||
                        reader.NamespaceURI != Package.W.NamespaceName || reader.LocalName != "comment") continue;
                    string key = reader.GetAttribute("id", Package.W.NamespaceName);
                    // A hit terminates the entire probe. Only a miss needs a complete
                    // index, shared by all later anchors including those in other stories.
                    if (key == id) return true;
                    if (!string.IsNullOrEmpty(key)) commentIds.Add(key);
                }
            }
            return false;
        }

        private bool Scan(string part)
        {
            bool main = part == Package.MainPart;
            using (var reader = package.Reader(part, true))
            {
                if (main)
                {
                    Package.MoveToBody(reader);
                    if (reader.IsEmptyElement) return false;
                }
                return ScanContent(reader, main, main ? reader.Depth : -1);
            }
        }

        private bool ScanContent(XmlReader reader, bool main, int endDepth)
        {
            int skippedDepth = -1;
            while (reader.Read())
            {
                if (reader.Depth <= endDepth) break;
                if (skippedDepth >= 0)
                {
                    if (reader.Depth == skippedDepth) skippedDepth = -1;
                    continue;
                }
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (reader.LocalName == "AlternateContent" && reader.NamespaceURI == ReviewMarkup.AlternateContent.NamespaceName)
                {
                    // A subtree reader leaves the outer reader on the closing tag.
                    // The next Read() must still visit the very next sibling.
                    XElement alternate;
                    using (var subtree = reader.ReadSubtree()) alternate = XElement.Load(subtree);
                    var branch = ReviewMarkup.Branch(alternate);
                    if (branch != null)
                        using (var nested = branch.CreateReader())
                            if (ScanContent(nested, main, -1)) return true;
                    continue;
                }
                if (reader.NamespaceURI != Package.W.NamespaceName) continue;
                string name = reader.LocalName;
                if (name == "footnote" || name == "endnote")
                {
                    if (!ReviewMarkup.IsNormalNote(reader.GetAttribute("type", Package.W.NamespaceName)) &&
                        !reader.IsEmptyElement) skippedDepth = reader.Depth;
                    continue;
                }
                if (ReviewMarkup.IsChange(name)) return true;
                if (ReviewMarkup.IsComment(name) && HasComment(reader.GetAttribute("id", Package.W.NamespaceName))) return true;
                if (main && (name == "headerReference" || name == "footerReference"))
                {
                    string id = reader.GetAttribute("id", Package.R.NamespaceName);
                    if (!string.IsNullOrEmpty(id)) headers.Add(id);
                }
            }
            return false;
        }
    }
}
