# Contributing

Thanks for helping! Bug reports, language packs and fixes are all welcome.

## Reporting a bug

Open an [issue](https://github.com/Sp0ck0x/claude-classic-outlook/issues/new/choose), and include:

- the plugin version, as shown by *Check Outlook connection*;
- your Outlook version;
- what you did and what happened.

**Don't paste real emails, customer data or your tracker.** Describe the problem, or use made-up data. For
security problems, see [SECURITY.md](SECURITY.md).

## Adding a language

Order emails are recognised through language packs in
[`server/src/outlook_mcp/languages.py`](server/src/outlook_mcp/languages.py). To add one:

1. Add an entry with the language's **keywords** for orders, invoices, deliveries and quotations. Use word stems:
   they match as substrings, ignoring case.
2. Add the **quoted-reply labels** Outlook uses in that language (`From:`, `Sent:`, `To:`, `-----Original
   Message-----`).
3. Optionally, translate the instructions sheet in [`scripts/make_template.py`](scripts/make_template.py) and
   generate `templates/Order-tracker-template-<XX>.xlsx` with `--lang`.
4. Run the tests (see below). `tests/test_languages.py` checks every pack automatically.

## Development

Everything except the Outlook connection runs on any OS, against a built-in fake mailbox:

```bash
cd server
uv run --extra dev pytest -q
```

- Keep pull requests small and focused, with a test for every change in behaviour.
- **Changes that users will notice** need a line in the next version's section of [CHANGELOG.md](CHANGELOG.md),
  written for users. It becomes the release notes and the "what's new" message in Claude.
- Don't bump the version in a pull request. Maintainers do that when releasing; see *Releasing a new version* in
  the [README](README.md#releasing-a-new-version).

## License

By contributing, you agree that your contributions are licensed under the [MIT License](LICENSE).
