# Quick Commerce Resume

Create an editable, single-column A4 résumé for grocery fulfillment, dark store operations and inventory roles. One local profile produces Word, plain text and Markdown, with optional PDF export. The command line editor asks questions and previews changes before saving. It works offline after setup.

The public example is fictional. Your personal information stays in `private/` and `build/`. Both folders are ignored by Git. **Share a Git archive of the code, never a ZIP of your entire working folder.**

## Start here

Use Python 3.10 or newer. In a terminal opened in this directory, run

```console
python -m pip install -r requirements.txt
python resume.py init
```

Skip `init` when your private profile already exists. For a new profile, replace every fictional field in `private/profile.json`. Use a text editor for education, additional experience, languages and full role history. The guided editor supports contact information, a summary, individual jobs and skills.

```console
python resume.py update
python resume.py review
python resume.py build --pdf
python resume.py verify
```

To build without a PDF converter, use `python resume.py build`. PDF export requires LibreOffice on PATH or desktop Word on Windows with an allowed local PowerShell script. If your computer restricts scripts, open the Word file and export to PDF manually. Save as `build/resume.pdf` and run `verify`.

The build folder is regenerated. Edit the profile to preserve changes. Backups of guided edits and previous PDFs go into `private/history/`. The project makes no network requests to review or format your résumé. Third-party editors or connected assistants may have their own data policies.

## Review a Dubai vacancy

Save the job description as UTF-8 text in `private/job.txt`. Then run

```console
python resume.py review private/job.txt
```

The reviewer compares a small dictionary of operational terms, including US and UK spelling variants. It separates matches from phrases to consider. A phrase match is not proof of expertise. Check duties and qualifications manually. The command never adds a keyword to your profile or estimates a hiring probability.

For instance, a posting that mentions scheduling does not establish that you wrote rosters. A grounded line might read “Moved associates from receiving to picking as live orders increased.” Use it only if true.

For market context see [talabat store operations in Dubai](https://careers.deliveryhero.com/job/store-leadership-in-dubai-uae-jid-10802) and [InstaShop picking operations](https://careers.deliveryhero.com/job/associate-personal-shopper-instashop-in-dubai-uae-jid-11942). Vacancies change. Compare each application against the actual posting.

## Update in conversation

Open your **local** project in a coding assistant that reads `AGENTS.md`. Example prompts

- “Review my résumé against private/job.txt. Separate evidence from missing experience. Show the three most useful changes.”
- “I now check damaged stock at receiving. Ask what I do with discrepancies, then update the bullet and show the change.”
- “Build a one-page inventory-focused version using only confirmed facts. Keep my exact job titles and dates.”

The CLI has no chatbot dependency. You choose whether to use a separate assistant. You can also use the Markdown export as a local `cv.md` source alongside [Career-Ops](https://github.com/career-ops-hq/career-ops). Keep it out of public commits.

## Quality checks

`verify` compares extracted words and reading order in the DOCX and any available PDF with the generated plain text. It checks for tables, embedded graphics and text boxes in the Word file. Review the rendered layout after edits. Page count depends on your content and fonts. Keywords and extraction checks cannot guarantee a particular ATS outcome.

```console
python -m unittest -v
git status --short
git archive --format=zip --output=../quick-commerce-resume.zip HEAD
```

The MIT license covers the code and fictional example. Personal profiles and job application documents are excluded.
