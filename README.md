# Word AI Assistant (`WordAddIn1`)

A lightweight C# VSTO task-pane add-in for **Microsoft Word** (2019 / 2021 / Microsoft 365) that brings local and cloud AI models directly into your document workflow—supporting **Ollama** (local offline models) as well as any **OpenAI-compatible API** (OpenRouter, Mistral, OpenAI, DeepSeek, Groq).

## Features

The **AI Assistant** pane docks on the right side of Word and provides four focused actions:

1. **Write text at cursor** — Generates new text from your prompt and inserts it at the cursor (or right before a selection) without overwriting existing content.
2. **Fix & improve selected text** — Corrects grammar, spelling, clarity, and style on your highlighted selection while preserving names, numbers, and original meaning.
3. **Summarize selected text** — Condenses your highlighted passage into a clean, 5-point structured summary.
4. **Read URL into blank document** — Downloads an HTTP/HTTPS webpage, strips navigation/scripts, and extracts or summarizes its content directly into a blank Word document.

### Technical Highlights

- **Local & Cloud Model Support:** Works with local **Ollama** (`http://localhost:11434/v1` — no API key required) as well as cloud providers.
- **Reasoning Model Ready:** Automatically strips `<think>...</think>` reasoning blocks (e.g., Qwen3, DeepSeek-R1) and Markdown code fences so only clean text is inserted into your document.
- **Thread-Safe Word Interop:** Captures document ranges on Word's UI thread and runs HTTP/AI calls asynchronously in the background so Word never freezes.
- **Zero External NuGet Dependencies:** Uses built-in .NET Framework 4.7.2 libraries (`System.Net.Http`, `System.Web.Extensions`).

---

## Quick Start (Provider Configuration)

Click **AI settings (API key, model)...** in the Word task pane and enter your endpoint, key, and model:

| Provider | Endpoint | API Key | Example Model |
| :--- | :--- | :--- | :--- |
| **Ollama (Local)** | `http://localhost:11434/v1` | *(leave blank)* | `qwen3:8b`, `qwen2.5:14b`, `llama3.1:8b` |
| **OpenRouter** | `[https://openrouter.ai/api/v1](https://openrouter.ai/api/v1)` | Your OpenRouter key | `google/gemma-3-12b-it:free` |
| **Mistral** | `[https://api.mistral.ai/v1](https://api.mistral.ai/v1)` | Your Mistral key | `mistral-small-latest` |
| **OpenAI** | `[https://api.openai.com/v1](https://api.openai.com/v1)` | Your OpenAI key | `gpt-4o-mini` |
| **DeepSeek** | `[https://api.deepseek.com/v1](https://api.deepseek.com/v1)` | Your DeepSeek key | `deepseek-chat` |
| **Groq** | `[https://api.groq.com/openai/v1](https://api.groq.com/openai/v1)` | Your Groq key | `llama-3.3-70b-versatile` |

Settings are saved locally on your PC at `%APPDATA%\WordAIAddin\settings.json`.

---

## Building from Source

### 1. Prerequisites

1. Download and install **Visual Studio Community** (2022 or 2026) with two workloads checked:
   - **.NET desktop development**
   - **Office/SharePoint development**
2. Microsoft Word (2019, 2021, or Microsoft 365 desktop) installed on Windows.

### 2. Project Setup

1. Clone or download this repository from `[https://github.com/vasylko668-wq/WordAddIn1](https://github.com/vasylko668-wq/WordAddIn1)`.
2. Open Visual Studio → **Create a new project** → choose **Word VSTO Add-in (C#)**.
3. Name the project **`WordAddIn1`** (matching the C# namespace across all source files) with **.NET Framework 4.7.2** (or 4.8).
4. Replace `ThisAddIn.cs` with the file from this repository, and add the remaining class files (`TaskPaneControl.cs`, `AiClient.cs`, `AiPrompts.cs`, `SettingsStore.cs`, `LinkReader.cs`, `WordHelper.cs`).
5. Under **Project → Add Reference → Assemblies**, enable:
   - `System.Web.Extensions`
   - `System.Net.Http`

### 3. Run or Install Permanently

- **Test in Debug Mode:** Press **F5** in Visual Studio to launch Word with the **AI Assistant** task pane open on the right.
- **Permanent Install:** Go to **Build → Publish WordAddIn1**, choose an output folder, and run the generated `setup.exe`.

---

## Project Structure

```text
WordAddIn1/
├── ThisAddIn.cs          # VSTO entry point; creates and docks the AI Assistant task pane
├── TaskPaneControl.cs    # WinForms task pane UI, background worker, and AI Settings dialog
├── AiClient.cs           # OpenAI-compatible /chat/completions HTTP client
├── AiPrompts.cs          # System and action-specific prompt templates
├── LinkReader.cs         # HTTP/HTTPS webpage fetcher with GZip/Deflate and HTML-to-text parser
├── SettingsStore.cs      # JSON settings persistence in %APPDATA%\WordAIAddin\settings.json
└── WordHelper.cs         # Thread-safe Word Interop range capture and text insertion

##Troubleshooting
**Pane does not appear**: In Word, open File → Options → Add-ins → Manage: COM Add-ins → Go... and ensure WordAddIn1 is checked.
**AI request failed (401) / (404) / (429)**: Check your API key (401), endpoint URL or model name (404), or provider rate limits (429).
**URL action says document must be blank**: Read URL into blank document requires an empty document (Ctrl + N) so it never overwrites existing work.

##License
MIT License