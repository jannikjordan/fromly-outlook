using System;
using Fromly.Core;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    internal enum SwapResult
    {
        Done,
        NoBookmark,
        Unsupported,
        MissingFile,
        Busy,
    }

    /// <summary>
    /// Replaces the signature inside a compose item's Word editor. Outlook marks the signature with
    /// the hidden bookmark "_MailAutoSig"; only that range is ever changed. Word is late bound, so
    /// the add-in needs no Word interop assembly.
    /// </summary>
    internal sealed class SignatureSwapper
    {
        internal const string Bookmark = "_MailAutoSig";

        // PR_ATTACH_CONTENT_ID: the name an HTML body uses for an attachment ("cid:...").
        private const string ContentIdProperty = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

        private const int MaxImages = 20;

        /// <summary>
        /// Anchor for an item without any signature: where Outlook itself puts one, after the two
        /// empty paragraphs it leaves for typing (seen in new mails, replies and forwards).
        /// </summary>
        internal const int SignatureSpot = -1;

        private readonly Ol.Application _app;
        private readonly SignatureStore _store;

        internal SignatureSwapper(Ol.Application app, SignatureStore store)
        {
            _app = app;
            _store = store;
        }

        /// <summary>
        /// True while a hidden helper item exists, so the compose watcher can ignore the window
        /// events it raises.
        /// </summary>
        internal bool InHelper { get; private set; }

        /// <summary>The signature's range, or null when the editor has no signature bookmark.</summary>
        internal static dynamic Range(dynamic editor)
        {
            if (editor == null)
            {
                return null;
            }
            editor.Bookmarks.ShowHidden = true;
            return (bool)editor.Bookmarks.Exists(Bookmark) ? editor.Bookmarks.Item(Bookmark).Range : null;
        }

        /// <summary>
        /// Puts <paramref name="target"/> in place of the signature. When Outlook has removed the
        /// signature and its bookmark, the new one goes to <paramref name="anchor"/>, where the old
        /// one started. Everything is prepared before the body is touched, and the change is one
        /// undo step; if it fails half way, that step is undone.
        /// </summary>
        internal SwapResult Apply(dynamic editor, Ol.OlBodyFormat format, SignatureTarget target, int? anchor, out string fingerprint)
        {
            fingerprint = null;
            if (format != Ol.OlBodyFormat.olFormatHTML && format != Ol.OlBodyFormat.olFormatPlain)
            {
                return SwapResult.Unsupported;
            }
            var range = Range(editor);
            if (range == null && anchor == null)
            {
                return SwapResult.NoBookmark;
            }
            if (range == null && target.Action == SignatureAction.Remove)
            {
                // Already gone: Outlook removed it.
                return SwapResult.Done;
            }

            string text = null;
            Ol.MailItem helper = null;
            object content = null;
            try
            {
                if (target.Action == SignatureAction.Insert)
                {
                    if (format == Ol.OlBodyFormat.olFormatPlain)
                    {
                        text = _store.Read(target.Name, ".txt")?.TrimEnd('\r', '\n');
                        if (text == null)
                        {
                            return SwapResult.MissingFile;
                        }
                    }
                    else
                    {
                        var html = _store.Read(target.Name, ".htm");
                        if (html == null)
                        {
                            return SwapResult.MissingFile;
                        }
                        // Word renders the HTML in a hidden item; its formatted content is copied over.
                        InHelper = true;
                        helper = (Ol.MailItem)_app.CreateItem(Ol.OlItemType.olMailItem);
                        helper.HTMLBody = EmbedImages(helper, Signature.DropLocalReferences(html));
                        dynamic helperEditor = helper.GetInspector.WordEditor;
                        content = helperEditor.Content.FormattedText;
                    }
                }

                dynamic undo = editor.Application.UndoRecord;
                if ((bool)undo.IsRecordingCustomRecord)
                {
                    return SwapResult.Busy;
                }
                var before = State(editor);
                undo.StartCustomRecord("Fromly signature");
                try
                {
                    range = Range(editor) ?? AnchorRange(editor, anchor.Value);
                    if (target.Action == SignatureAction.Remove)
                    {
                        range.Text = "";
                    }
                    else if (text != null)
                    {
                        range.Text = text;
                    }
                    else
                    {
                        range.FormattedText = content;
                    }
                    // Replacing the text drops the bookmark; set it on the new content (or the empty
                    // spot) so the next swap finds it.
                    editor.Bookmarks.Add(Bookmark, range);
                    undo.EndCustomRecord();
                    var after = Range(editor);
                    fingerprint = after == null ? null : Signature.Fingerprint((string)after.WordOpenXML);
                }
                catch
                {
                    try
                    {
                        if ((bool)undo.IsRecordingCustomRecord)
                        {
                            undo.EndCustomRecord();
                        }
                    }
                    catch (Exception ex)
                    {
                        Log.Error("Closing the signature undo step failed", ex);
                    }
                    RollBack(editor, before);
                    throw;
                }
                return SwapResult.Done;
            }
            finally
            {
                if (helper != null)
                {
                    try
                    {
                        helper.Close(Ol.OlInspectorClose.olDiscard);
                    }
                    catch (Exception ex)
                    {
                        Log.Error("Closing the signature helper failed", ex);
                    }
                }
                InHelper = false;
            }
        }

        // Pictures in the signature folder load only as attachments of the helper item (Word in
        // Outlook ignores file URLs there), so each becomes one with a content id. Other local or
        // network paths are dropped: Outlook would not send them either, and fetching them could
        // hand Windows credentials to a remote share. Web pictures stay links, as Outlook keeps them.
        private string EmbedImages(Ol.MailItem helper, string html)
        {
            var embedded = new System.Collections.Generic.Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            return Signature.RewriteSources(html, url =>
            {
                if (Signature.IsLinkedSource(url))
                {
                    return null;
                }
                var path = embedded.Count < MaxImages ? _store.ImagePath(url) : null;
                if (path == null)
                {
                    Log.Info("Signature: picture source left out, not a file of the signature folder");
                    return "";
                }
                if (!embedded.TryGetValue(path, out var contentId))
                {
                    contentId = $"fromly-sig-{embedded.Count + 1}";
                    var attachment = helper.Attachments.Add(path, Ol.OlAttachmentType.olByValue, 0);
                    attachment.PropertyAccessor.SetProperty(ContentIdProperty, contentId);
                    embedded[path] = contentId;
                }
                return "cid:" + contentId;
            });
        }

        // An empty spot at the anchor, inside the document.
        private static dynamic AnchorRange(dynamic editor, int anchor)
        {
            if (anchor == SignatureSpot)
            {
                // Paragraphs are added at the end, so text the user may already have typed stays put.
                while ((int)editor.Paragraphs.Count < 3)
                {
                    editor.Content.InsertParagraphAfter();
                }
                var start = (int)editor.Paragraphs.Item(3).Range.Start;
                return editor.Range(start, start);
            }
            var end = (int)editor.Content.End - 1;
            var position = Math.Max(0, Math.Min(anchor, end));
            return editor.Range(position, position);
        }

        // The signature's fingerprint and the body's length, to tell whether a failed swap changed anything.
        private static string State(dynamic editor)
        {
            var range = Range(editor);
            var signature = range == null ? "" : Signature.Fingerprint((string)range.WordOpenXML);
            return signature + "|" + (int)editor.Content.End;
        }

        // Undo the custom record only if the body really changed: an empty record would make
        // Undo take back the user's own last edit instead.
        private static void RollBack(dynamic editor, string before)
        {
            try
            {
                if (State(editor) == before)
                {
                    return;
                }
                editor.Undo(1);
                Log.Info("Signature swap failed and was undone");
            }
            catch (Exception ex)
            {
                Log.Error("Undoing a failed signature swap failed", ex);
            }
        }
    }
}
