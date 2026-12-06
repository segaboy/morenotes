# Developing MoreMarkdown

For routine verification, run `Test-MoreMarkdown.ps1` yourself from this directory and inspect the generated report. The user can keep working in OneNote during the run. Report a skipped native check separately from the checks that passed.

The `-Live` round-trip tests and desktop caret probes navigate OneNote. Use the background suite for ordinary changes. Keep interactive desktop verification separate and identify the specific behavior that needs it.
