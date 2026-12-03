# Updating the research profile

Edit the [public Word CV](data/Academic_CV_John_Co_Reyes.docx) first. It holds the role titles and dates, project contributions, publication credits, and public contact links. The two paragraphs under **Research profile** also serve as the website introduction and LinkedIn About text. Keep the current role first under **Research experience**.

From the repository root, run the following with Python 3, python-docx 1.2 or later, and LibreOffice installed.

```sh
python scripts/update_profile.py
python scripts/update_profile.py --check
python scripts/update_profile.py --linkedin
```

The first command exports the public PDF, updates the marked role and biography in the static homepage, and refreshes the [LinkedIn profile text](data/LinkedIn_Profile.txt). Open the PDF after exporting to check page breaks. The second command compares the generated text with the Word file. The last command prints the headline, About text, and experience entries to review in the LinkedIn editor.

When changing jobs, also review the short career paragraph and DeepMind history in `index.html`. For a new paper, add its verified citation to `publications.html` and choose whether to feature it on the homepage or in the CV. Commit the Word file, PDF, and website edits together. LinkedIn changes take effect when saved on LinkedIn.
