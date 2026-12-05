# Slides to News

Turn a Google Slides deck or a Word document into the front page of an old-fashioned newspaper.

**Try it live:** [daily-slide-nikou.streamlit.app](https://daily-slide-nikou.streamlit.app)

Slides to News is a small [Streamlit](https://streamlit.io) web app written in Python.
You type your name and upload a slide deck exported from Google Slides (`.pptx`) or a
Word document (`.docx`). The app lays it out as a newspaper story in *The Daily Slide*. It has a headline, a byline,
columns of text with your pictures between them, a drop cap and a pull quote. You can
download the finished page as a web page to keep.

The code is kept simple on purpose so it can be read and changed in a first
computer science (CS 1) course.

---

## How to use it

1. **Type your name** in the sidebar. It becomes the byline ("By Your Name").
2. **Get your file ready.** Use either of these:
   - **A Google Slides deck**, exported as a PowerPoint file:
     1. Open your presentation in Google Slides.
     2. Click the **File** menu at the top left.
     3. Choose **Download**, then **Microsoft PowerPoint (.pptx)**.
     4. Your browser saves a `.pptx` file, usually in your **Downloads** folder.
   - **A Word document** (`.docx`) from Microsoft Word or Google Docs
     (in Google Docs, choose **File > Download > Microsoft Word (.docx)**).
     **Using Apple Pages?** Choose **File > Export To > Word…** first and save the `.docx`
     file. The app reminds you of this under the upload box.
3. **Upload the file** in the sidebar. Your newspaper appears right away.
4. **Click "Download newspaper"** in the sidebar to save the page as an `.html` file.
   Open it in any web browser to see it again later.

The app asks for your name before it shows the article, and only makes the article
once it has both a name and a file.

## How your slides become a story

| From your slides                     | On the newspaper page                                   |
| ------------------------------------ | ------------------------------------------------------- |
| Title of the **first** slide         | The big **headline**                                    |
| Pictures on the first slide          | Large photos under the headline                         |
| Title of the **second** slide        | The smaller, italic **subheadline** under the headline  |
| Your name (typed in the sidebar)     | The **byline**                                          |
| Text of the second slide             | The start of the article, beginning with a **drop cap** |
| Each slide after the second          | A **section** with its title as a small heading         |
| Text on each slide                   | Split into a left and a right **column**                |
| Pictures on each slide               | Placed in a middle column **between the text columns**  |
| The longest sentence in the article  | A big **pull quote** in the middle of the article       |

Any other text on the first slide, such as its subtitle, is not used.

## How a Word document becomes a story

A Word document has no slides, so the app splits it into sections and treats each section
like a slide.

| From your Word document                                  | On the newspaper page                          |
| -------------------------------------------------------- | ---------------------------------------------- |
| The paragraph in the **Title** style                     | The big **headline**                           |
| The first line, if no paragraph uses the Title style     | The big **headline**                           |
| A paragraph in the **Subtitle** style                    | The smaller **subheadline**                    |
| Paragraphs before the first heading                      | The start of the article, with the **drop cap** |
| Each **heading** (Heading 1, Heading 2, ...)             | A new **section**, with the heading as its title |
| Paragraphs under a heading                               | That section's text, split into two **columns** |
| Pictures                                                 | Placed **between the columns** of the section they appear in |
| The longest sentence                                     | The **pull quote**                             |

If there is no Subtitle and no text between the headline and the first heading, that
first heading becomes the subheadline instead, just as a second slide's title would.

## Features

- **Masthead.** Every page starts with the newspaper's name, *The Daily Slide*, in a
  blackletter font. Above it is a "Vol. I — No. 1 / Late Edition" line. Below it are
  a motto and a strip with "Established 2026", today's date and "Price Five Cents".
- **Old newspaper look.** Serif fonts throughout (UnifrakturMaguntia, Playfair Display
  and Old Standard TT from Google Fonts), an off-white paper background that darkens
  toward the edges, thin printed lines between columns, double rules between sections,
  and faded black-and-white photos.
- **PowerPoint or Word.** Upload a `.pptx` slide deck or a `.docx` Word document. Both
  turn into the same kind of newspaper article. The upload box has a note for Google
  Slides and Apple Pages users on how to export the right kind of file.
- **Headline, subheadline and byline** taken from the first two slides (or the Word
  document's Title and Subtitle) and your name.
- **Columns with pictures between them.** Each slide's (or section's) text is split into
  two columns, with its pictures in a middle column.
- **Drop cap.** The first letter of the article is large and drops down into the first
  lines, like a printed newspaper.
- **Pull quote.** The app finds the longest sentence in the article and shows it in
  large italic type between thick rules, halfway through the story.
- **Works on phones.** On narrow screens the columns stack on top of each other. The
  masthead shrinks to stay on one line, and the date strip switches to a short form
  ("Est. 2026 · Sat. Dec. 05, 2026 · 5 Cents") so it fits on one line too.
- **Download as HTML.** The "Download newspaper" button saves the whole page, masthead
  and all, as one `.html` file named after the headline, such as
  `local-robot-wins-spelling-bee.html`. The pictures are stored inside the file, so
  nothing else needs to be kept with it.
- **Friendly error messages.** If the uploaded file can't be read as a PowerPoint or Word
  file (a renamed file or a broken download), or if it has no slides or writing in it,
  the app explains what went wrong instead of crashing.
- **About section.** A collapsible "About Slides to News" section at the bottom of the
  sidebar repeats the Google Slides and Apple Pages export steps, and explains how slides
  and Word documents become a story.

## Run it on your own computer

You need Python 3.10 or newer.

```bash
git clone https://github.com/nikouzar/slides-to-news.git
cd slides-to-news
python3 -m venv .venv
source .venv/bin/activate        # On Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Streamlit opens the app in your browser, usually at <http://localhost:8501>.

## Deploy it on Streamlit Community Cloud

1. Push this repository to GitHub.
2. Go to [share.streamlit.io](https://share.streamlit.io) and choose **Create app**.
3. Pick this repository, the `main` branch, and `app.py` as the main file.

Streamlit Community Cloud installs the packages listed in `requirements.txt` and uses the
theme in `.streamlit/config.toml`. The live app at
[daily-slide-nikou.streamlit.app](https://daily-slide-nikou.streamlit.app) is deployed
this way.

## Project files

| File                     | What it is                                                         |
| ------------------------ | ------------------------------------------------------------------ |
| `app.py`                 | The whole app                                                      |
| `requirements.txt`       | The Python packages the app needs (`streamlit`, `python-pptx`, `python-docx`) |
| `.streamlit/config.toml` | The app's theme: paper colors and serif fonts                      |
| `README.md`              | This file                                                          |

## A tour of the code

`app.py` is split into three parts, in the order the program runs.

**Part 1: Reading the uploaded file** turns either kind of file into the same thing: a
list of dictionaries, one per slide, like `{"title": ..., "text": [...], "images": [...]}`.

- `make_image_data_url` turns a picture into a "data URL", which stores the picture as
  text so it can live inside a web page.
- PowerPoint files are read with [python-pptx](https://python-pptx.readthedocs.io).
  `get_slide_title`, `get_slide_text` and `get_slide_images` each pull one kind of thing
  out of a slide, and `read_presentation` builds the list of slides.
- Word documents are read with [python-docx](https://python-docx.readthedocs.io).
  `read_word_document` goes through the paragraphs in order, uses each paragraph's
  style (Title, Subtitle, Heading) to decide where it goes, and starts a new section at
  each heading. `get_paragraph_images` finds the pictures inside a paragraph.
- `read_file` looks at the file name and calls the right reader.
- `split_into_sentences` and `find_longest_sentence` find the sentence for the pull quote,
  using loops over letters, paragraphs and slides.

**Part 2: Making the newspaper page** builds the page as strings of HTML.

- `NEWSPAPER_STYLE` holds the CSS that gives the page its newspaper look. Each rule has
  a comment explaining what it does.
- Small `make_..._html` functions each build one piece: the masthead, a section, the
  pull quote, and the whole article. `make_html_file` wraps the page in a complete HTML
  document for the download, and `make_file_name` turns the headline into a file name.
- `show_html` and `show_message` put HTML on the Streamlit page.

**Part 3: The main program** builds the sidebar (name, upload, download, About) and
decides what to show. It uses `if` / `elif` / `else` to ask for a name, then a file, and
`try` / `except` to catch files that can't be read. The article's HTML is built once,
then shown on the screen and offered as the download, so the file always matches what
you see.

Ideas the code practices: functions with parameters and default values, lists,
dictionaries, `for` loops, `range`, string building with f-strings, `if` / `elif` /
`else`, and `try` / `except`.

## Limitations

- Only a slide's title, its text boxes and its pictures are used. Tables, charts, speaker
  notes, and shapes grouped together in Google Slides are skipped.
- In Word documents, only ordinary paragraphs, headings and pictures are used. Tables,
  text boxes, headers, footers and footnotes are skipped.
- Pictures in old Windows formats (EMF and WMF) are skipped, because web browsers can't
  show them.
- Sentences are split at every `.`, `!` and `?`, so text like "Dr. Smith" or "3.5" can
  be cut in the wrong place when choosing the pull quote.
- The fonts load from Google Fonts, so they need an internet connection. Without one, the
  page falls back to Georgia.
- The upload box only accepts files whose names end in `.pptx` or `.docx`. Older `.ppt`
  and `.doc` files, `.pages` files and other file types are refused by Streamlit before
  the app sees them.
