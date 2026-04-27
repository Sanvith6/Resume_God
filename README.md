# Resume God

A simple Streamlit resume builder made for my own convenience.

This app takes resume details through a clean web form and generates a formatted `.docx` resume from `template_resume.docx`. The template controls the layout, spacing, fonts, bullets, and section styling, so the output stays consistent without recreating the resume design in code.

## Features

- Streamlit-based resume form
- Uses an existing Word template for formatting
- Generates a downloadable `updated_resume.docx`
- Supports clickable project repository links
- Supports clickable certification links
- Preserves bold labels in project and technology sections
- Keeps the resume layout close to the original template

## Project Files

```text
app.py
requirements.txt
template_resume.docx
README.md
.gitignore
```

## Run Locally

Install dependencies:

```bash
pip install -r requirements.txt
```

Start the app:

```bash
streamlit run app.py
```

Open the local URL shown by Streamlit, fill in the resume fields, generate the resume, and download the `.docx` file.

## Notes

- Keep `template_resume.docx` in the same folder as `app.py`.
- Generated resumes are ignored by Git.
- For links without `https://`, the app automatically converts website-style links such as `www.example.com` into browser-ready links.
