# Slides to News

Turn a Google Slides deck into the front page of an old-fashioned newspaper.

**Try it live:** [daily-slide-nikou.streamlit.app](https://daily-slide-nikou.streamlit.app)

Slides to News is a small [Streamlit](https://streamlit.io) web app written in Python.
You type your name, upload a slide deck exported from Google Slides, and the app lays
your slides out as a newspaper story in *The Daily Slide*. It has a headline, a byline,
columns of text with your pictures between them, a drop cap and a pull quote. You can
download the finished page as a web page to keep.

The code is kept simple on purpose so it can be read and changed in a first
computer science (CS 1) course.

---

## How to use it

1. **Type your name** in the sidebar. It becomes the byline ("By Your Name").
2. **Export your deck from Google Slides** as a PowerPoint file:
   1. Open your presentation in Google Slides.
   2. Click the **File** menu at the top left.
   3. Choose **Download**, then **Microsoft PowerPoint (.pptx)**.
   4. Your browser saves a `.pptx` file, usually in your **Downloads** folder.
3. **Upload the `.pptx` file** in the sidebar. Your newspaper appears right away.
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

## Features

- **Masthead.** Every page starts with the newspaper's name, *The Daily Slide*, in a
  blackletter font. Above it is a "Vol. I — No. 1 / Late Edition" line. Below it are
  a motto and a strip with "Established 2026", today's date and "Price Five Cents".
- **Old newspaper look.** Serif fonts throughout (UnifrakturMaguntia, Playfair Display
  and Old Standard TT from Google Fonts), an off-white paper background that darkens
  toward the edges, thin printed lines between columns, double rules between sections,
  and faded black-and-white photos.
- **Headline, subheadline and byline** taken from the first two slides and your name.
- **Columns with pictures between them.** Each slide's text is split into two columns,
  with the slide's pictures in a middle column.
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
- **Friendly error messages.** If the uploaded file can't be read as a PowerPoint (a
  renamed file or a broken download), or if the PowerPoint has no slides, the app
  explains what went wrong instead of crashing.
- **About section.** A collapsible "About Slides to News" section at the bottom of the
  sidebar repeats the Google Slides export steps and how slides become a story.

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
| `requirements.txt`       | The Python packages the app needs (`streamlit`, `python-pptx`)     |
| `.streamlit/config.toml` | The app's theme: paper colors and serif fonts                      |
| `README.md`              | This file                                                          |

## A tour of the code

`app.py` is split into three parts, in the order the program runs.

**Part 1: Reading the PowerPoint file** uses
[python-pptx](https://python-pptx.readthedocs.io) to read the uploaded file.

- `get_slide_title`, `get_slide_text` and `get_slide_images` each pull one kind of thing
  out of a slide. Pictures become "data URLs", which store the picture as text so it can
  live inside a web page.
- `read_presentation` turns the file into a list of dictionaries, one per slide:
  `{"title": ..., "text": [...], "images": [...]}`.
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
- Pictures in old Windows formats (EMF and WMF) are skipped, because web browsers can't
  show them.
- Sentences are split at every `.`, `!` and `?`, so text like "Dr. Smith" or "3.5" can
  be cut in the wrong place when choosing the pull quote.
- The fonts load from Google Fonts, so they need an internet connection. Without one, the
  page falls back to Georgia.
- The upload box only accepts files whose names end in `.pptx`. Older `.ppt` files and
  other file types are refused by Streamlit before the app sees them.
