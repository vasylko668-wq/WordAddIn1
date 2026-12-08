// WordHelper.cs
// Captures Word ranges on the Word UI thread and applies AI results to those
// captured ranges. No Word Interop calls should be made from background threads.

using System;
using Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public sealed class WordTarget
    {
        internal Document Document { get; private set; }
        internal Range TargetRange { get; private set; }

        public string SourceText { get; private set; }
        public bool IsSelection { get; private set; }

        internal WordTarget(Document document, Range targetRange, string sourceText, bool isSelection)
        {
            Document = document;
            TargetRange = targetRange;
            SourceText = sourceText ?? String.Empty;
            IsSelection = isSelection;
        }
    }

    public static class WordHelper
    {
        // Option 1: capture the current insertion point. If text is selected,
        // the range is collapsed to its start, so generated text is inserted
        // before the selection without deleting or replacing it.
        public static WordTarget CaptureInsertionPoint()
        {
            Application app = Globals.ThisAddIn.Application;
            Document doc = app.ActiveDocument;
            if (doc == null)
                throw new InvalidOperationException("No active Word document is open.");

            Range range = app.Selection.Range.Duplicate;
            bool hadSelection = range.Start != range.End;

            range.Collapse(WdCollapseDirection.wdCollapseStart);

            return new WordTarget(doc, range, String.Empty, hadSelection);
        }

        // Options 2 and 3: require an actual text selection. Never fall back
        // to the entire document.
        public static WordTarget CaptureSelectedText()
        {
            Application app = Globals.ThisAddIn.Application;
            Document doc = app.ActiveDocument;
            if (doc == null)
                throw new InvalidOperationException("No active Word document is open.");

            Range range = app.Selection.Range.Duplicate;
            if (range.Start == range.End)
                throw new InvalidOperationException("Select the text you want the AI to process.");

            string source = CleanSelectionText(range.Text);
            if (String.IsNullOrWhiteSpace(source))
                throw new InvalidOperationException("The selected range does not contain readable text.");

            return new WordTarget(doc, range, source, true);
        }

        // Option 4: only permit a blank document. The final paragraph mark
        // Word keeps in every document is ignored by the blank check.
        public static WordTarget CaptureBlankDocumentInsertionPoint()
        {
            Application app = Globals.ThisAddIn.Application;
            Document doc = app.ActiveDocument;
            if (doc == null)
                throw new InvalidOperationException("No active Word document is open.");

            string currentText = doc.Content.Text ?? String.Empty;
            string visibleText = currentText.Replace("\r", "")
                                            .Replace("\n", "")
                                            .Replace("\a", "")
                                            .Replace("\t", "")
                                            .Trim();

            if (visibleText.Length > 0)
                throw new InvalidOperationException(
                    "The URL action can only be used in a blank Word document. Open a new blank document and try again.");

            Range range = doc.Range(doc.Content.Start, doc.Content.Start);
            return new WordTarget(doc, range, String.Empty, false);
        }

        // Option 1: insert at the captured cursor position. Existing text,
        // including any selected text, remains in the document.
        public static void InsertAtCapturedPoint(WordTarget target, string text)
        {
            EnsureTarget(target);
            if (String.IsNullOrEmpty(text))
                throw new InvalidOperationException("The AI returned an empty response.");

            target.TargetRange.InsertBefore(ToWordLineBreaks(text));
        }

        // Options 2 and 3: replace only the range that was selected when
        // Run was clicked, even if the user changes the current selection later.
        public static void ReplaceCapturedSelection(WordTarget target, string text)
        {
            EnsureTarget(target);
            if (!target.IsSelection)
                throw new InvalidOperationException("The original selection is no longer available.");

            if (String.IsNullOrEmpty(text))
                throw new InvalidOperationException("The AI returned an empty response.");

            target.TargetRange.Text = ToWordLineBreaks(text);
        }

        // Option 4: populate the captured blank document at its beginning.
        public static void InsertIntoBlankDocument(WordTarget target, string text)
        {
            EnsureTarget(target);
            if (String.IsNullOrEmpty(text))
                throw new InvalidOperationException("The AI returned an empty response.");

            target.TargetRange.InsertBefore(ToWordLineBreaks(text));
        }

        private static void EnsureTarget(WordTarget target)
        {
            if (target == null || target.Document == null || target.TargetRange == null)
                throw new InvalidOperationException("The original Word insertion point is unavailable.");
        }

        private static string CleanSelectionText(string text)
        {
            if (text == null)
                return String.Empty;

            // Word uses end-of-cell markers in table selections. Keep paragraph
            // boundaries, but remove non-text cell markers and outer whitespace.
            return text.Replace('\a', ' ').Trim();
        }

        // Word uses carriage returns for paragraph breaks.
        private static string ToWordLineBreaks(string text)
        {
            return (text ?? String.Empty).Replace("\r\n", "\n")
                                         .Replace("\r", "\n")
                                         .Replace("\n", "\r");
        }
    }
}
