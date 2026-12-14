# Security

## Your API key

- Excel Overlay asks for **your own** Anthropic API key on first run. It is encrypted with Windows DPAPI for your Windows account and saved to `%LOCALAPPDATA%\ExcelOverlay\api_key.bin`. Other Windows accounts on the same PC can't decrypt it.
- It is never printed, logged, shown in the window, or written in plain text. It is sent only to Anthropic's API.
- If `ANTHROPIC_API_KEY` is already set in your environment, that key is used instead and nothing is saved.
- Tray icon > **Forget saved API key** removes it. You can also revoke a key at any time at console.anthropic.com.

## Your screenshots

Screenshots stay in memory, are sent only to Anthropic's API, and are gone when you press Clear or quit. Nothing is written to disk or logged.

## Reporting a vulnerability

Please use GitHub's [private vulnerability reporting](../../security/advisories/new) instead of a public issue.
