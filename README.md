# Interview Review

A Codex skill for reviewing completed job interviews from recordings or transcripts. It creates a formatted `.docx` report with question-by-question feedback, evidence-based sample answers, strengths, prioritized fixes, and interviewer information from the candidate's questions.

## Install

Copy this directory to `~/.codex/skills/interview-review`. Start a new Codex session if the skill does not appear in the available skills list.

Provide an interview transcript and ask Codex to review it. Audio recordings require a transcription capability in the current session. Provide the candidate's résumé or project history to ground the feedback in their experience. The report is written to the requested output directory, or the current writable workspace by default.

## Files

- `SKILL.md` describes when to invoke the skill and its workflow.
- `references/report.md` defines the report structure and formatting.
- `scripts/interview_docx.py` extracts text from `.docx` files and renders review JSON as a formatted Word document using only the Python standard library.

## Word helper

```powershell
python scripts/interview_docx.py extract path\to\transcript.docx
python scripts/interview_docx.py render path\to\review.json path\to\output
```

The render command expects UTF-8 JSON following the field schema documented in `references/report.md`.

## License

MIT. See [LICENSE](LICENSE).
