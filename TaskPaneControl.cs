// TaskPaneControl.cs
// Four actions:
// 1. Write text at the cursor (or before a selection) without replacing content.
// 2. Fix selected text.
// 3. Summarize selected text.
// 4. Read a URL and populate a blank document.

using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace WordAddIn1
{
    public class TaskPaneControl : UserControl
    {
        private readonly ComboBox actionBox;
        private readonly TextBox instructionBox;
        private readonly TextBox linkBox;
        private readonly Button runButton;
        private readonly Button settingsButton;
        private readonly Label statusLabel;
        private bool busy;

        public TaskPaneControl()
        {
            Width = 320;
            Height = 460;

            Label actionLabel = MakeLabel("What should the AI do?", 10, 10);

            actionBox = new ComboBox();
            actionBox.Left = 10;
            actionBox.Top = 30;
            actionBox.Width = 296;
            actionBox.DropDownStyle = ComboBoxStyle.DropDownList;
            actionBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            actionBox.Items.AddRange(new object[]
            {
                "Write text at cursor",
                "Fix & improve selected text",
                "Summarize selected text",
                "Read URL into blank document"
            });
            actionBox.SelectedIndex = 0;

            Label instructionLabel = MakeLabel("Instructions / question:", 10, 62);

            instructionBox = new TextBox();
            instructionBox.Left = 10;
            instructionBox.Top = 82;
            instructionBox.Width = 296;
            instructionBox.Height = 70;
            instructionBox.Multiline = true;
            instructionBox.ScrollBars = ScrollBars.Vertical;
            instructionBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            linkBox = new TextBox();
            linkBox.Left = 10;
            linkBox.Top = 158;
            linkBox.Width = 296;
            linkBox.Visible = false;
            linkBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            runButton = new Button();
            runButton.Left = 10;
            runButton.Top = 158;
            runButton.Width = 296;
            runButton.Height = 34;
            runButton.Text = "Run";
            runButton.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            settingsButton = new Button();
            settingsButton.Left = 10;
            settingsButton.Top = 200;
            settingsButton.Width = 296;
            settingsButton.Height = 26;
            settingsButton.Text = "AI settings (API key, model)...";
            settingsButton.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            statusLabel = new Label();
            statusLabel.Left = 10;
            statusLabel.Top = 236;
            statusLabel.Width = 296;
            statusLabel.Height = 160;
            statusLabel.AutoSize = false;

            Controls.Add(actionLabel);
            Controls.Add(actionBox);
            Controls.Add(instructionLabel);
            Controls.Add(instructionBox);
            Controls.Add(linkBox);
            Controls.Add(runButton);
            Controls.Add(settingsButton);
            Controls.Add(statusLabel);

            actionBox.SelectedIndexChanged += ActionBox_SelectedIndexChanged;
            runButton.Click += RunButton_Click;
            settingsButton.Click += SettingsButton_Click;
        }

        private static Label MakeLabel(string text, int left, int top)
        {
            Label label = new Label();
            label.Text = text;
            label.Left = left;
            label.Top = top;
            label.AutoSize = true;
            return label;
        }

        private void ActionBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            bool isLink = actionBox.SelectedIndex == 3;
            linkBox.Visible = isLink;

            int runTop = isLink ? 188 : 158;
            runButton.Top = runTop;
            settingsButton.Top = runTop + 42;
            statusLabel.Top = runTop + 76;
        }

        private void SettingsButton_Click(object sender, EventArgs e)
        {
            if (!busy)
                ShowSettingsDialog();
        }

        private void RunButton_Click(object sender, EventArgs e)
        {
            if (busy)
                return;

            Settings settings = SettingsStore.Load();
            if (settings == null || String.IsNullOrWhiteSpace(settings.ApiKey))
            {
                ShowSettingsDialog();
                statusLabel.Text = "Enter your AI API key in AI settings first.";
                return;
            }

            int action = actionBox.SelectedIndex;
            string instruction = instructionBox.Text.Trim();
            string linkUrl = linkBox.Text.Trim();

            if ((action == 0 || action == 3) && instruction.Length == 0)
            {
                statusLabel.Text = action == 0
                    ? "Describe the text you want the AI to write."
                    : "Describe what you want the AI to take from the webpage.";
                return;
            }

            if (action == 3 && linkUrl.Length == 0)
            {
                statusLabel.Text = "Enter a webpage URL.";
                return;
            }

            WordTarget target;
            try
            {
                // All Word Interop capture happens here, on Word's UI thread.
                if (action == 0)
                {
                    target = WordHelper.CaptureInsertionPoint();
                }
                else if (action == 1 || action == 2)
                {
                    target = WordHelper.CaptureSelectedText();
                }
                else if (action == 3)
                {
                    target = WordHelper.CaptureBlankDocumentInsertionPoint();
                }
                else
                {
                    statusLabel.Text = "Select a valid action.";
                    return;
                }
            }
            catch (Exception ex)
            {
                statusLabel.Text = ex.Message;
                return;
            }

            busy = true;
            runButton.Enabled = false;
            actionBox.Enabled = false;
            statusLabel.Text = action == 3 ? "Preparing to read webpage..." : "Sending request...";

            // The background method uses only strings and HTTP/API clients.
            // The captured Word range is retained and touched only in the
            // BeginInvoke callback on Word's UI thread.
            ThreadPool.QueueUserWorkItem(delegate
            {
                RunJob(settings, action, instruction, linkUrl, target);
            });
        }

        private void RunJob(Settings settings, int action, string instruction,
                            string linkUrl, WordTarget target)
        {
            try
            {
                string linkText = null;
                if (action == 3)
                {
                    SetStatusSafe("Reading webpage...");
                    linkText = LinkReader.ReadText(linkUrl);
                }

                string sourceText = (action == 1 || action == 2) ? target.SourceText : String.Empty;
                string prompt = AiPrompts.Build(action, instruction, sourceText, linkText, false);

                SetStatusSafe("Waiting for AI response...");
                AiClient client = new AiClient(settings);
                string result = CleanUpResult(client.Complete(AiPrompts.SystemPrompt, prompt));

                if (String.IsNullOrWhiteSpace(result))
                    throw new InvalidOperationException("The AI returned an empty response.");

                if (!IsHandleCreated || IsDisposed)
                    return;

                BeginInvoke(new Action(delegate
                {
                    try
                    {
                        // Apply the result to the exact Word range captured
                        // before the background request began.
                        if (action == 0)
                        {
                            WordHelper.InsertAtCapturedPoint(target, result);
                        }
                        else if (action == 1 || action == 2)
                        {
                            WordHelper.ReplaceCapturedSelection(target, result);
                        }
                        else if (action == 3)
                        {
                            WordHelper.InsertIntoBlankDocument(target, result);
                        }

                        statusLabel.Text = "Done.";
                    }
                    catch (Exception ex)
                    {
                        statusLabel.Text = "Could not update Word: " + ex.Message;
                    }
                    finally
                    {
                        SetBusy(false);
                    }
                }));
            }
            catch (Exception ex)
            {
                SetStatusSafe("Error: " + ex.Message);
                if (IsHandleCreated && !IsDisposed)
                {
                    try
                    {
                        BeginInvoke(new Action(delegate { SetBusy(false); }));
                    }
                    catch { }
                }
            }
        }

        private void SetBusy(bool value)
        {
            busy = value;
            if (!IsDisposed)
            {
                runButton.Enabled = !value;
                actionBox.Enabled = !value;
            }
        }

        private void SetStatusSafe(string text)
        {
            try
            {
                if (IsDisposed || !IsHandleCreated)
                    return;

                if (InvokeRequired)
                    BeginInvoke(new Action(delegate { if (!IsDisposed) statusLabel.Text = text; }));
                else
                    statusLabel.Text = text;
            }
            catch
            {
                // The task pane may be closing.
            }
        }

        private static string CleanUpResult(string text)
        {
            text = (text ?? String.Empty).Trim();

            if (text.StartsWith("```"))
            {
                int firstNewline = text.IndexOf('\n');
                if (firstNewline >= 0)
                    text = text.Substring(firstNewline + 1);

                int lastFence = text.LastIndexOf("```");
                if (lastFence >= 0)
                    text = text.Substring(0, lastFence);

                text = text.Trim();
            }

            return text;
        }

        private void ShowSettingsDialog()
        {
            Settings settings = SettingsStore.Load();

            Form form = new Form();
            form.Text = "AI Settings";
            form.ClientSize = new Size(430, 200);
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.StartPosition = FormStartPosition.CenterParent;

            Label endpointLabel = MakeLabel("API endpoint (OpenAI-compatible):", 12, 12);
            TextBox endpointBox = new TextBox();
            endpointBox.Left = 12;
            endpointBox.Top = 32;
            endpointBox.Width = 406;
            endpointBox.Text = settings.Endpoint;

            Label keyLabel = MakeLabel("API key:", 12, 62);
            TextBox keyBox = new TextBox();
            keyBox.Left = 12;
            keyBox.Top = 82;
            keyBox.Width = 406;
            keyBox.Text = settings.ApiKey;
            keyBox.UseSystemPasswordChar = true;

            Label modelLabel = MakeLabel("Model:", 12, 112);
            TextBox modelBox = new TextBox();
            modelBox.Left = 12;
            modelBox.Top = 132;
            modelBox.Width = 406;
            modelBox.Text = settings.Model;

            Button saveButton = new Button();
            saveButton.Text = "Save";
            saveButton.Left = 226;
            saveButton.Top = 164;
            saveButton.Width = 90;

            Button cancelButton = new Button();
            cancelButton.Text = "Cancel";
            cancelButton.Left = 328;
            cancelButton.Top = 164;
            cancelButton.Width = 90;

            saveButton.Click += delegate
            {
                settings.Endpoint = endpointBox.Text.Trim();
                settings.ApiKey = keyBox.Text.Trim();
                settings.Model = modelBox.Text.Trim();
                SettingsStore.Save(settings);
                form.Close();
            };

            cancelButton.Click += delegate { form.Close(); };

            form.Controls.Add(endpointLabel);
            form.Controls.Add(endpointBox);
            form.Controls.Add(keyLabel);
            form.Controls.Add(keyBox);
            form.Controls.Add(modelLabel);
            form.Controls.Add(modelBox);
            form.Controls.Add(saveButton);
            form.Controls.Add(cancelButton);

            form.ShowDialog(this);
        }
    }
}
