# Contributing

Bug reports, ideas, and code are welcome. You do not need to write code to help: a file that converts badly is a useful report.

## Report a problem or suggest something

1. Search the [open issues](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues) first.
2. Open a [new issue](https://github.com/DrBham/Hybrid-Document-To-Markdown/issues/new/choose) and choose the form that fits.

Issues are public. Never attach a private document. Make a small file with invented text that shows the same problem.

Report security holes privately, as [SECURITY.md](SECURITY.md) describes.

## Change the code

For anything larger than a small fix, open an issue first, so that we agree on the change before you spend time on it.

1. Fork the repository and create a branch.
2. Set up the project as in [Run from source](README.md#-run-from-source). You need Windows 10 or 11 and Python 3.13.
3. Make the change, with a test that fails without it.
4. Run all tests:

   ```powershell
   python -m pytest -q
   ```

5. Open a pull request against `main`. GitHub runs the same tests on it.

## What a change must respect

- Documents stay on the computer. The app connects to the internet only when the user presses **Update**.
- Text from a document is untrusted. It must not become active HTML, a script, or a file path.
- Nothing is dropped silently. What cannot be converted gets a note in the result.
- The app must run on a computer with 2 GB of memory, and the download must stay small. Discuss a new dependency in an issue first.
- Test files must be your own or free to share, without personal data.

Text for the user of the app, comments, and commit messages are in English.

## License

Your contribution is released under the [MIT License](LICENSE) of this project.
