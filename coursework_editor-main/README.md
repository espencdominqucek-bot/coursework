# Coursework Editor

A browser-based DOCX editor with rich-text formatting, edit history, formatted downloads, and AI-assisted revisions.

## Run locally

```bash
npm install
npm run dev
```

## Configure AI

The server can use either a GitHub Models token or an OpenAI API key. GitHub Models is useful when a GitHub account has access to GitHub Models.

### GitHub Models

PowerShell:

```powershell
$env:GITHUB_TOKEN="your_github_personal_access_token"
$env:AI_MODEL="gpt-4o-mini"
npm run dev
```

Bash:

```bash
GITHUB_TOKEN=your_github_personal_access_token AI_MODEL=gpt-4o-mini npm run dev
```

### OpenAI

PowerShell:

```powershell
$env:OPENAI_API_KEY="your_api_key"
$env:AI_MODEL="gpt-4o-mini"
npm run dev
```

The token or API key remains on the server and is not exposed to the browser. When neither credential is configured, normal DOCX editing and download still work, but AI revision is unavailable.

GitHub Copilot itself is an interactive coding assistant and does not expose a general-purpose “type into this website” API. This app instead uses a server-configured model provider to revise selected text inside its editor.

## Use

1. Choose or drag in a `.docx` file (up to 20 MB).
2. Edit text and use the formatting toolbar.
3. Select a passage, choose an revision style, and click **Revise selection**.
4. Review the result, verify facts and citations, and download the document.

## Formatting notes

Common paragraph styles, inline formatting, headings, quotes, and lists are supported. Images, headers/footers, comments, tracked changes, and exact Word page layout may not be preserved.
