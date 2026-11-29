# Security

pptx-vo-elevenlabs is a small personal tool. It has automated tests but no independent security audit.

## Your API key

- The script reads `ELEVENLABS_API_KEY` from the environment or from a `.env` file next to the script or in the
  current folder. Only variables that start with `ELEVENLABS_` are read from `.env`.
- `.env` is listed in `.gitignore`. Start from `.env.example` and never commit the real file.
- The key is sent only to `https://api.elevenlabs.io`, in the `xi-api-key` header. `ELEVENLABS_API_BASE` exists for the
  tests' local fake server: any host other than localhost is refused, so a variable cannot send the key elsewhere.
- Give the key only the permissions it needs: *Text to Speech*, plus *User: Read* and *Voices: Read* if you want the
  credit and voice checks.
- If a key ends up in a commit, a log or a chat, revoke it in ElevenLabs first, then clean up.

## Your texts

The `VO:` lines are sent to ElevenLabs to generate the audio. Everything else in the deck stays on your computer.
The optional audio check runs faster-whisper locally.

## Checks on every push

The CI runs the tests (against the local fake server, with no key), a secret scan of the whole history (gitleaks),
static analysis (Bandit) and a check of the runtime dependencies for known vulnerabilities (pip-audit).

## Report a problem

Use the repository's **Security** tab and choose **Report a vulnerability**. If the button is not there, open an issue
that asks for a private contact, without technical details. Never include API keys, decks or audio files.

Only the latest version is supported. There is no promised response time.
