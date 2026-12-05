"""
Slides to News
--------------
Upload a Google Slides deck (File > Download > Microsoft PowerPoint .pptx)
or a Word document (.docx) and see it laid out as a newspaper article,
which you can download as a web page.

Run it with:   streamlit run app.py
"""

import base64
import datetime
import html

import streamlit as st
from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation


# ---------------------------------------------------------------------------
# Part 1: Reading the uploaded file
# ---------------------------------------------------------------------------
# Whether the user uploads a PowerPoint or a Word document, we turn it into
# the same thing: a list of "slides". Each slide is a dictionary like this:
#     {"title": "...", "text": ["paragraph", ...], "images": ["data:image/png;base64,...", ...]}
# Part 2 then makes the newspaper page from that list.


def make_image_data_url(image_type, image_bytes):
    """Turn a picture into a "data URL" that can live inside a web page.

    A data URL is the picture's bytes written as text, like
    "data:image/png;base64,iVBORw0...". image_type is something like "image/png".
    Returns an empty string for pictures that web browsers can't show.
    """
    # Web browsers can't show these two old Windows picture types.
    if image_type in ["image/x-emf", "image/x-wmf"]:
        return ""
    image_text = base64.b64encode(image_bytes).decode("ascii")
    return f"data:{image_type};base64,{image_text}"


# --- Reading a PowerPoint file (.pptx) with python-pptx ---

def get_slide_title(slide):
    """Return the title text of a slide, or an empty string if it has none."""
    if slide.shapes.title is None:
        return ""
    return slide.shapes.title.text.strip()


def get_slide_text(slide):
    """Return a list of the paragraphs of text on a slide (not the title)."""
    paragraphs = []
    for shape in slide.shapes:
        # Skip the title, because we already have it.
        if shape == slide.shapes.title:
            continue
        # Only some shapes (like text boxes) hold text.
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                text = paragraph.text.strip()
                if text != "":
                    paragraphs.append(text)
    return paragraphs


def get_slide_images(slide):
    """Return a list of the images on a slide, as data URLs."""
    images = []
    for shape in slide.shapes:
        # Picture shapes have an "image" attribute that holds the picture.
        if hasattr(shape, "image"):
            url = make_image_data_url(shape.image.content_type, shape.image.blob)
            if url != "":
                images.append(url)
    return images


def read_presentation(file):
    """Read a .pptx file and return a list of slides."""
    presentation = Presentation(file)
    slides = []
    for slide in presentation.slides:
        slides.append({
            "title": get_slide_title(slide),
            "text": get_slide_text(slide),
            "images": get_slide_images(slide),
        })
    return slides


# --- Reading a Word document (.docx) with python-docx ---
# A Word document has no slides, so we split it into sections instead:
#   - The paragraph in Word's "Title" style is the headline (like the first slide).
#     If no paragraph uses that style, the first line of the document is the headline.
#   - A paragraph in the "Subtitle" style is the subheadline, and the paragraphs
#     before the first heading start the article (like the second slide).
#   - Every heading ("Heading 1", "Heading 2", ...) starts a new section (like a new slide).


def get_paragraph_images(paragraph, document):
    """Return a list of the images inside a Word paragraph, as data URLs."""
    images = []
    # Inside the .docx file, each picture in a paragraph is an <a:blip> tag.
    # Its "r:embed" id tells us where the picture's bytes are stored.
    for blip in paragraph._element.xpath(".//a:blip"):
        image_id = blip.get(qn("r:embed"))
        if image_id is None:
            continue
        image_part = document.part.related_parts[image_id]
        url = make_image_data_url(image_part.content_type, image_part.blob)
        if url != "":
            images.append(url)
    return images


def new_section(title):
    """Return a new, empty section (shaped just like a slide)."""
    return {"title": title, "text": [], "images": []}


def read_word_document(file):
    """Read a .docx file and return a list of sections, shaped like slides."""
    document = Document(file)

    # First, check whether any paragraph uses Word's "Title" style.
    has_title_style = False
    for paragraph in document.paragraphs:
        if paragraph.style.name == "Title" and paragraph.text.strip() != "":
            has_title_style = True

    title_section = new_section("")  # like the first slide: just the headline
    intro_section = new_section("")  # like the second slide: the start of the article
    sections = [title_section, intro_section]
    found_title = False

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        style = str(paragraph.style.name)

        if text == "":
            pass  # an empty line (it may still hold a picture, added below)
        elif not found_title and (style == "Title" or not has_title_style):
            title_section["title"] = text
            found_title = True
        elif style == "Subtitle":
            intro_section["title"] = text
        elif style.startswith("Heading"):
            sections.append(new_section(text))
        else:
            sections[-1]["text"].append(text)

        # Pictures belong to whichever section we are in right now.
        sections[-1]["images"] = sections[-1]["images"] + get_paragraph_images(paragraph, document)

    # Keep the title section, plus every other section that has something in it.
    result = [title_section]
    for section in sections[1:]:
        if section["title"] != "" or len(section["text"]) > 0 or len(section["images"]) > 0:
            result.append(section)

    # A document with no words and no pictures has nothing to put in the paper.
    if not found_title and len(result) == 1:
        return []
    return result


def read_file(uploaded_file):
    """Read an uploaded PowerPoint or Word file and return a list of slides."""
    if uploaded_file.name.lower().endswith(".docx"):
        return read_word_document(uploaded_file)
    else:
        return read_presentation(uploaded_file)


# --- Finding the pull quote ---


def split_into_sentences(paragraph):
    """Split a paragraph into a list of sentences.

    A sentence ends with a period, an exclamation mark or a question mark.
    """
    sentences = []
    current = ""
    for letter in paragraph:
        current = current + letter
        if letter in ".!?":
            sentences.append(current.strip())
            current = ""
    # Keep any words left over after the last . ! or ?
    if current.strip() != "":
        sentences.append(current.strip())
    return sentences


def find_longest_sentence(slides):
    """Return the longest sentence in the article's text (every slide after the first)."""
    longest = ""
    for slide in slides[1:]:
        for paragraph in slide["text"]:
            for sentence in split_into_sentences(paragraph):
                if len(sentence) > len(longest):
                    longest = sentence
    return longest


# ---------------------------------------------------------------------------
# Part 2: Making the newspaper page
# ---------------------------------------------------------------------------
# Each function here builds a piece of the page as a string of HTML.
# The main program shows that HTML on the screen, and the Download button
# saves the very same HTML to a file.

# CSS that makes the page look like an old printed newspaper.
# The fonts come from Google Fonts:
#   UnifrakturMaguntia - the blackletter font for the newspaper's name
#   Playfair Display   - a bold serif font for headlines
#   Old Standard TT    - a classic serif font for the article text
NEWSPAPER_STYLE = """
<style>
@import url('https://fonts.googleapis.com/css2?family=UnifrakturMaguntia&family=Playfair+Display:ital,wght@0,700;0,900;1,400&family=Old+Standard+TT:ital,wght@0,400;0,700;1,400&display=swap');

/* Off-white paper, a little darker at the edges like old newsprint.
   (.stApp is the page inside Streamlit, body is the page in the saved file.) */
body, .stApp {
    background-color: #f3ecd9;
    background-image: radial-gradient(ellipse at center, #f7f1e1 40%, #e8dcc0 100%);
    color: #2a2520;
}
.stApp header {
    background: transparent;
}
.main .block-container, [data-testid="stMainBlockContainer"] {
    max-width: 1100px;
}
body {
    margin: 0;
    padding: 24px;
}
.page {
    max-width: 1100px;
    margin: 0 auto;
    container-type: inline-size;
}

/* The top strip with the volume, date and price. */
.ear {
    display: flex;
    justify-content: space-between;
    font-family: "Old Standard TT", Georgia, serif;
    font-size: 0.8em;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #2a2520;
}
/* The newspaper's name always stays on one line. Its size is the smaller of
   5em and a share of the box's width (1cqi is 1% of the box's width),
   so it shrinks on phones and stays big on wide screens. */
.masthead-box {
    container-type: inline-size;
}
.masthead {
    font-family: "UnifrakturMaguntia", "Old English Text MT", serif;
    font-size: min(5em, 14cqi);
    white-space: nowrap;
    line-height: 1.1;
    text-align: center;
    color: #1a1714;
    border-top: 4px solid #1a1714;
    border-bottom: 1px solid #1a1714;
    padding-top: 10px;
}
.motto {
    font-family: "Old Standard TT", Georgia, serif;
    font-style: italic;
    text-align: center;
    margin-top: 4px;
}
.dateline {
    display: flex;
    justify-content: space-between;
    font-family: "Old Standard TT", Georgia, serif;
    font-size: 0.85em;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    border-top: 3px double #1a1714;
    border-bottom: 3px double #1a1714;
    padding: 4px 2px;
    margin-bottom: 24px;
    white-space: nowrap;
}

/* Each part of the strip has a long and a short version.
   When there is room we show the long one, and on narrow screens
   (like phones, or with the sidebar open) we show the short one. */
.dateline-box {
    container-type: inline-size;
}
.short {
    display: none;
}
@container (max-width: 640px) {
    .dateline {
        font-size: 0.7em;
        letter-spacing: 0.03em;
    }
    .dateline .long {
        display: none;
    }
    .dateline .short {
        display: inline;
    }
}
.headline {
    font-family: "Playfair Display", Georgia, serif;
    font-size: 3.2em;
    font-weight: 900;
    text-align: center;
    line-height: 1.05;
    color: #1a1714;
}
.subheadline {
    font-family: "Playfair Display", Georgia, serif;
    font-style: italic;
    font-size: 1.6em;
    text-align: center;
    line-height: 1.2;
    margin-top: 8px;
    color: #2a2520;
}
.byline {
    font-family: "Old Standard TT", Georgia, serif;
    font-variant: small-caps;
    letter-spacing: 0.05em;
    text-align: center;
    border-top: 1px solid #1a1714;
    border-bottom: 1px solid #1a1714;
    width: fit-content;
    min-width: 40%;
    margin: 12px auto 24px auto;
    padding: 2px 16px;
}
.subhead {
    font-family: "Playfair Display", Georgia, serif;
    font-weight: 700;
    font-size: 1.5em;
    text-align: center;
    margin: 10px 0;
}
.article {
    font-family: "Old Standard TT", Georgia, serif;
    font-size: 1.05em;
    line-height: 1.5;
    text-align: justify;
    hyphens: auto;
    text-indent: 1.5em;
    margin-bottom: 0.4em;
}

/* A pull quote: a sentence from the article, shown big between thick rules. */
.pullquote {
    font-family: "Playfair Display", Georgia, serif;
    font-style: italic;
    font-size: 1.8em;
    line-height: 1.3;
    text-align: center;
    color: #1a1714;
    border-top: 4px solid #1a1714;
    border-bottom: 4px solid #1a1714;
    width: 80%;
    margin: 24px auto;
    padding: 16px 8px;
}

/* A big first letter that drops down into the first few lines. */
.dropcap {
    text-indent: 0;
}
.dropcap::first-letter {
    float: left;
    font-family: "Playfair Display", Georgia, serif;
    font-weight: 900;
    font-size: 4.6em;
    line-height: 0.8;
    padding: 6px 8px 0 0;
    color: #1a1714;
}

/* Columns: a row of boxes side by side, with a thin printed line between them.
   The text columns are wider than the middle column of pictures. */
.row {
    display: flex;
    gap: 1em;
    margin-bottom: 8px;
}
.column {
    flex: 2;
}
.pictures {
    flex: 1.5;
}
.column + .column {
    border-left: 1px solid #9c917b;
    padding-left: 1em;
}
/* On narrow screens (like phones) the columns stack on top of each other. */
@container (max-width: 640px) {
    .row {
        flex-direction: column;
    }
    .column + .column {
        border-left: none;
        padding-left: 0;
    }
}

/* Black-and-white photos with a slightly faded, yellowed look. */
.page img {
    width: 100%;
    height: auto;
    object-fit: contain;
    margin-bottom: 8px;
    filter: grayscale(100%) sepia(25%) contrast(1.1);
    border: 1px solid #1a1714;
}

/* The double line between sections of the article. */
.page hr {
    border: none;
    border-top: 3px double #1a1714;
    margin: 24px 0;
}
</style>
"""


def make_text_html(paragraphs, drop_cap=False):
    """Return the HTML for a list of paragraphs.

    If drop_cap is True, the first paragraph starts with a big letter.
    """
    result = ""
    for i in range(len(paragraphs)):
        style = "article"
        if drop_cap and i == 0:
            style = "article dropcap"
        # html.escape makes characters like < and > show up correctly.
        text = html.escape(paragraphs[i])
        result = result + f'<div class="{style}">{text}</div>'
    return result


def make_images_html(images):
    """Return the HTML for a list of images."""
    result = ""
    for image in images:
        result = result + f'<img src="{image}" alt="">'
    return result


def make_section_html(slide, show_title=True, drop_cap=False):
    """Return the HTML for one slide as one section of the article.

    The text is split into a left column and a right column,
    and the slide's images go in the middle column between them.
    If show_title is False, the slide's title is left out.
    If drop_cap is True, the text starts with a big first letter.
    """
    result = ""
    if show_title and slide["title"] != "":
        result = result + f'<div class="subhead">{html.escape(slide["title"])}</div>'

    # Split the paragraphs into two halves.
    half = (len(slide["text"]) + 1) // 2
    left_text = slide["text"][:half]
    right_text = slide["text"][half:]

    result = result + '<div class="row">'
    result = result + '<div class="column">' + make_text_html(left_text, drop_cap) + '</div>'
    if len(slide["images"]) > 0:
        result = result + '<div class="column pictures">' + make_images_html(slide["images"]) + '</div>'
    result = result + '<div class="column">' + make_text_html(right_text) + '</div>'
    result = result + '</div>'
    return result


def make_pull_quote_html(quote):
    """Return the HTML for a sentence in big letters between thick lines, like a newspaper pull quote."""
    return f'<div class="pullquote">&ldquo;{html.escape(quote)}&rdquo;</div>'


def make_masthead_html():
    """Return the HTML for the newspaper's name and the date at the top of the page."""
    today = datetime.date.today()
    long_date = today.strftime("%A, %B %d, %Y")   # like "Saturday, December 05, 2026"
    short_date = today.strftime("%a. %b. %d, %Y")  # like "Sat. Dec. 05, 2026"

    return (
        '<div class="ear"><span>Vol. I &mdash; No. 1</span><span>Late Edition</span></div>'
        '<div class="masthead-box"><div class="masthead">The Daily Slide</div></div>'
        '<div class="motto">&ldquo;Every Slide Tells a Story&rdquo;</div>'
        '<div class="dateline-box"><div class="dateline">'
        '<span><span class="long">Established 2026</span><span class="short">Est. 2026</span></span>'
        f'<span><span class="long">{long_date}</span><span class="short">{short_date}</span></span>'
        '<span><span class="long">Price Five Cents</span><span class="short">5 Cents</span></span>'
        '</div></div>'
    )


def get_headline(slides):
    """Return the headline: the first slide's title."""
    headline = slides[0]["title"]
    if headline == "":
        headline = "Untitled Story"
    return headline


def make_article_html(slides, byline):
    """Return the HTML for the headline, byline and article text for the slides."""
    result = f'<div class="headline">{html.escape(get_headline(slides))}</div>'

    # The second slide's title is a smaller subheadline under the headline.
    if len(slides) > 1 and slides[1]["title"] != "":
        result = result + f'<div class="subheadline">{html.escape(slides[1]["title"])}</div>'

    result = result + f'<div class="byline">By {html.escape(byline)}</div>'

    # The first slide's pictures (if any) go right under the headline.
    result = result + make_images_html(slides[0]["images"])

    # Every slide after the first becomes a section of the article.
    article_slides = slides[1:]

    # The pull quote goes after the section in the middle of the article.
    quote = find_longest_sentence(slides)
    middle = (len(article_slides) - 1) // 2

    for i in range(len(article_slides)):
        if i == 0:
            # The second slide's text starts the article, with a big drop cap.
            # We leave out its title, because it is already the subheadline.
            result = result + make_section_html(article_slides[i], show_title=False, drop_cap=True)
        else:
            result = result + make_section_html(article_slides[i])

        if i == middle and quote != "":
            result = result + make_pull_quote_html(quote)
        else:
            result = result + '<hr>'
    return result


def make_html_file(page_html, title):
    """Wrap the page in a complete HTML document that can be saved as a file."""
    return (
        "<!DOCTYPE html>\n"
        '<html lang="en">\n'
        "<head>\n"
        '<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
        f"<title>{html.escape(title)}</title>\n"
        f"{NEWSPAPER_STYLE}\n"
        "</head>\n"
        "<body>\n"
        f'<div class="page">{page_html}</div>\n'
        "</body>\n"
        "</html>\n"
    )


def make_file_name(headline):
    """Turn a headline like "Robot Wins!" into a file name like "robot-wins.html"."""
    name = ""
    for letter in headline.lower():
        if letter.isalnum():
            name = name + letter
        elif letter == " " and not name.endswith("-"):
            name = name + "-"
    name = name.strip("-")
    if name == "":
        name = "newspaper"
    return name + ".html"


def show_html(page_html):
    """Show a piece of HTML on the Streamlit page."""
    st.markdown(f'<div class="page">{page_html}</div>', unsafe_allow_html=True)


def show_message(message):
    """Show a short message on the page in the newspaper's style."""
    st.markdown(f'<div class="article">{message}</div>', unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Part 3: The main program
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Slides to News", layout="wide")

st.sidebar.title("Slides to News")

# Step 1: the user types their name for the byline.
name = st.sidebar.text_input("1. Type your name for the byline")
name = name.strip()

# Step 2: the user uploads their slides or Word document.
st.sidebar.write("2. Upload your slides (.pptx) or a Word document (.docx).")
uploaded_file = st.sidebar.file_uploader("Upload your file", type=["pptx", "docx"])
st.sidebar.caption(
    "**Google Slides:** choose **File > Download > Microsoft PowerPoint (.pptx)** first.  \n"
    "**Apple Pages:** choose **File > Export To > Word…** first, then upload the .docx file."
)

# The masthead is always at the top of the page.
st.markdown(NEWSPAPER_STYLE, unsafe_allow_html=True)
show_html(make_masthead_html())

# Only make the article once we have both a name and a file.
if name == "":
    show_message("Type your name in the sidebar so we can put it on your article.")
elif uploaded_file is None:
    show_message("Now upload a PowerPoint or Word file in the sidebar to turn it into a newspaper article.")
else:
    # Reading the file can fail if it isn't really a PowerPoint or Word file
    # (for example, a renamed photo or a broken download). "try" lets us
    # catch that problem and show a friendly message instead of crashing.
    try:
        slides = read_file(uploaded_file)
    except Exception:
        slides = None

    if slides is None:
        st.error(
            "Sorry, we couldn't read that file. Please make sure it is a PowerPoint (.pptx) "
            "or Word (.docx) file. In Google Slides, choose **File > Download > Microsoft "
            "PowerPoint (.pptx)**. In Apple Pages, choose **File > Export To > Word…**. "
            "Then upload the file you get."
        )
    elif len(slides) == 0:
        st.error(
            "That file doesn't have any slides or writing in it, so there's nothing to put in the paper. "
            "Add some and try again!"
        )
    else:
        # Build the article once...
        article_html = make_article_html(slides, name)
        headline = get_headline(slides)

        # ...show it on the screen under the masthead...
        show_html(article_html)

        # ...and let the user save the same page, masthead and all, as an HTML file.
        page_html = make_masthead_html() + article_html
        st.sidebar.write("3. Save your newspaper as a web page you can keep.")
        st.sidebar.download_button(
            "Download newspaper",
            data=make_html_file(page_html, headline),
            file_name=make_file_name(headline),
            mime="text/html",
            on_click="ignore",
        )

# The About section goes at the bottom of the sidebar.
st.sidebar.divider()
with st.sidebar.expander("About Slides to News"):
    st.markdown(
        """
Slides to News turns a slide deck into a front-page newspaper story.

You can upload a slide deck (.pptx) or a Word document (.docx).

**How to export your deck from Google Slides**

1. Open your presentation in Google Slides.
2. Click the **File** menu at the top left.
3. Choose **Download**, then **Microsoft PowerPoint (.pptx)**.
4. Your browser saves a `.pptx` file, usually in your **Downloads** folder.
5. Upload that file in step 2 above.

**Using Apple Pages?** Choose **File > Export To > Word…**, save the
`.docx` file, and upload that.

**How your slides become a story**

- The first slide's title is the big headline.
- The second slide's title is the smaller subheadline.
- Every slide after the first becomes a section of the article,
  with its pictures placed between the columns of text.
- The longest sentence becomes a pull quote.

**How a Word document becomes a story**

- The paragraph in the **Title** style is the headline
  (or the first line, if nothing uses that style).
- A paragraph in the **Subtitle** style is the subheadline.
- Each **heading** starts a new section of the article.
- Paragraphs and pictures go into the section they appear in.
"""
    )
