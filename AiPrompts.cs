// AiPrompts.cs
// Version 3: focused prompts for the four Word task-pane actions.

using System;

namespace WordAddIn1
{
    public static class AiPrompts
    {
        public static string SystemPrompt
        {
            get
            {
                return "You are an assistant embedded in Microsoft Word. " +
                       "Follow the user's task and use the supplied source text when one is provided. " +
                       "Return only the final content intended for insertion into the Word document. " +
                       "Do not add explanations, prefaces, comments, quotation marks, or Markdown code fences. " +
                       "Preserve the language of the supplied text unless the user explicitly requests another language. " +
                       "Follow explicit user instructions about writing style and tone. " +
                       "When the user has not requested a style or tone change, preserve the original style and tone. " +
                       "Preserve names, figures, and factual details unless the user explicitly asks to change them.";
            }
        }

        // Kept compatible with the existing TaskPaneControl call shape.
        public static string Build(int action, string instruction, string documentText,
                                   string linkText, bool wasWholeDocument)
        {
            instruction = instruction ?? String.Empty;
            documentText = documentText ?? String.Empty;
            linkText = linkText ?? String.Empty;

            switch (action)
            {
                case 0:
                    return "Write content for a Microsoft Word document. " +
                           "Follow the user's instruction below. " +
                           "Return only the text to insert.\n\n" +
                           "USER INSTRUCTION:\n" + instruction;

                case 1:
                    if (String.IsNullOrWhiteSpace(documentText))
                        throw new ArgumentException("There is no selected text to correct.");

                    return "Edit and improve only the selected text below. " +
                           "Correct spelling, grammar, punctuation, and sentence structure. " +
                           "Rebuild sentences when necessary to improve clarity and readability. " +
                           "Preserve the original meaning, names, figures, and factual information. " +
                           "Apply the user's requested writing style and tone. " +
                           "If no style or tone change is requested, preserve the original style and tone. " +
                           "Do not add unsupported information or summarize the text. " +
                           "Return the complete revised text only.\n\n" +
                           "USER'S EDITING INSTRUCTIONS:\n" + instruction +
                           "\n\nSELECTED TEXT:\n" + documentText;

                case 2:
                    if (String.IsNullOrWhiteSpace(documentText))
                        throw new ArgumentException("There is no selected text to summarize.");

                    return "Summarize only the selected text below into exactly five key points. " +
                           "Use a numbered list from 1 to 5. " +
                           "Give each point a short, descriptive heading followed by a concise explanation. " +
                           "Limit each point to no more than two sentences. " +
                           "Focus on the most important facts, findings, and conclusions. " +
                           "Retain essential statistics, figures, and specific details. " +
                           "Combine related information and remove repetition. " +
                           "Use precise, objective language. " +
                           "Do not add information, assumptions, or recommendations that are not present in the source. " +
                           "Do not include an introduction, general overview, or conclusion. " +
                           "Return only the five numbered key points.\n\n" +
                           "SELECTED TEXT:\n" + documentText;

                case 3:
                    if (String.IsNullOrWhiteSpace(linkText))
                        throw new ArgumentException("The webpage did not provide readable text.");

                    return "Use only the webpage content supplied below. " +
                           "Complete the user's instruction using facts from that page. " +
                           "Do not invent missing details. If the page does not contain enough information, state that briefly. " +
                           "Return only the content to place in the blank Word document.\n\n" +
                           "USER INSTRUCTION:\n" + instruction +
                           "\n\nWEBPAGE CONTENT:\n" + linkText;

                default:
                    throw new ArgumentOutOfRangeException("action", "Unknown task-pane action.");
            }
        }
    }
}
