"""
Slides to News
--------------
Upload a Google Slides deck (File > Download > Microsoft PowerPoint .pptx)
and see it laid out as a newspaper article.

Run it with:   streamlit run app.py
"""

import datetime
import html

import streamlit as st
from pptx import Presentation


# ---------------------------------------------------------------------------
# Part 1: Reading the PowerPoint file
# ---------------------------------------------------------------------------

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
    """Return a list of the images on a slide, as raw bytes."""
    images = []
    for shape in slide.shapes:
        # Picture shapes have an "image" attribute that holds the picture.
        if hasattr(shape, "image"):
            images.append(shape.image.blob)
    return images


def read_presentation(file):
    """Read a .pptx file and return a list of slides.

    Each slide is a dictionary like this:
        {"title": "...", "text": ["paragraph", ...], "images": [bytes, ...]}
    """
    presentation = Presentation(file)
    slides = []
    for slide in presentation.slides:
        slides.append({
            "title": get_slide_title(slide),
            "text": get_slide_text(slide),
            "images": get_slide_images(slide),
        })
    return slides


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
# Part 2: Showing the newspaper page
# ---------------------------------------------------------------------------

# CSS that makes the page look like an old printed newspaper.
# The fonts come from Google Fonts:
#   UnifrakturMaguntia - the blackletter font for the newspaper's name
#   Playfair Display   - a bold serif font for headlines
#   Old Standard TT    - a classic serif font for the article text
NEWSPAPER_STYLE = """
<style>
@import url('https://fonts.googleapis.com/css2?family=UnifrakturMaguntia&family=Playfair+Display:ital,wght@0,700;0,900;1,400&family=Old+Standard+TT:ital,wght@0,400;0,700;1,400&display=swap');

/* Off-white paper, a little darker at the edges like old newsprint. */
.stApp {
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
    width: 40%;
    margin: 12px auto 24px auto;
    padding: 2px;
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

/* A thin printed line between the columns of text.
   (Only on wide screens: on phones the columns stack on top of each other.) */
@media (min-width: 640px) {
    [data-testid="stColumn"] + [data-testid="stColumn"] {
        border-left: 1px solid #9c917b;
        padding-left: 1em;
    }
}

/* Black-and-white photos with a slightly faded, yellowed look. */
[data-testid="stImage"] img {
    filter: grayscale(100%) sepia(25%) contrast(1.1);
    border: 1px solid #1a1714;
    border-radius: 0;
}
hr {
    border-top: 3px double #1a1714 !important;
}
</style>
"""


def show_text(paragraphs, drop_cap=False):
    """Show a list of paragraphs in newspaper style.

    If drop_cap is True, the first paragraph starts with a big letter.
    """
    for i in range(len(paragraphs)):
        style = "article"
        if drop_cap and i == 0:
            style = "article dropcap"
        # html.escape makes characters like < and > show up correctly.
        text = html.escape(paragraphs[i])
        st.markdown(f'<div class="{style}">{text}</div>', unsafe_allow_html=True)


def show_message(message):
    """Show a short message on the page in the newspaper's style."""
    st.markdown(f'<div class="article">{message}</div>', unsafe_allow_html=True)


def show_section(slide, show_title=True, drop_cap=False):
    """Show one slide as one section of the article.

    The text is split into a left column and a right column,
    and the slide's images go in the middle column between them.
    If show_title is False, the slide's title is left out.
    If drop_cap is True, the text starts with a big first letter.
    """
    if show_title and slide["title"] != "":
        st.markdown(f'<div class="subhead">{html.escape(slide["title"])}</div>', unsafe_allow_html=True)

    # Split the paragraphs into two halves.
    half = (len(slide["text"]) + 1) // 2
    left_text = slide["text"][:half]
    right_text = slide["text"][half:]

    if len(slide["images"]) > 0:
        left, middle, right = st.columns([2, 1.5, 2])
        with middle:
            for image in slide["images"]:
                st.image(image, width="stretch")
    else:
        left, right = st.columns(2)

    with left:
        show_text(left_text, drop_cap)
    with right:
        show_text(right_text)


def show_pull_quote(quote):
    """Show a sentence in big letters between thick lines, like a newspaper pull quote."""
    st.markdown(
        f'<div class="pullquote">&ldquo;{html.escape(quote)}&rdquo;</div>',
        unsafe_allow_html=True,
    )


def show_masthead():
    """Show the newspaper's name and the date at the top of the page."""
    today = datetime.date.today()
    long_date = today.strftime("%A, %B %d, %Y")   # like "Saturday, December 05, 2026"
    short_date = today.strftime("%a. %b. %d, %Y")  # like "Sat. Dec. 05, 2026"

    st.markdown(NEWSPAPER_STYLE, unsafe_allow_html=True)
    st.markdown(
        '<div class="ear"><span>Vol. I &mdash; No. 1</span><span>Late Edition</span></div>',
        unsafe_allow_html=True,
    )
    st.markdown('<div class="masthead-box"><div class="masthead">The Daily Slide</div></div>', unsafe_allow_html=True)
    st.markdown('<div class="motto">&ldquo;Every Slide Tells a Story&rdquo;</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="dateline-box"><div class="dateline">'
        '<span><span class="long">Established 2026</span><span class="short">Est. 2026</span></span>'
        f'<span><span class="long">{long_date}</span><span class="short">{short_date}</span></span>'
        '<span><span class="long">Price Five Cents</span><span class="short">5 Cents</span></span>'
        '</div></div>',
        unsafe_allow_html=True,
    )


def show_article(slides, byline):
    """Show the headline, byline and article text for the slides."""
    # The first slide's title is the headline.
    headline = slides[0]["title"]
    if headline == "":
        headline = "Untitled Story"
    st.markdown(f'<div class="headline">{html.escape(headline)}</div>', unsafe_allow_html=True)

    # The second slide's title is a smaller subheadline under the headline.
    if len(slides) > 1 and slides[1]["title"] != "":
        subheadline = slides[1]["title"]
        st.markdown(f'<div class="subheadline">{html.escape(subheadline)}</div>', unsafe_allow_html=True)

    st.markdown(f'<div class="byline">By {html.escape(byline)}</div>', unsafe_allow_html=True)

    # The first slide's pictures (if any) go right under the headline.
    for image in slides[0]["images"]:
        st.image(image, width="stretch")

    # Every slide after the first becomes a section of the article.
    article_slides = slides[1:]

    # The pull quote goes after the section in the middle of the article.
    quote = find_longest_sentence(slides)
    middle = (len(article_slides) - 1) // 2

    for i in range(len(article_slides)):
        if i == 0:
            # The second slide's text starts the article, with a big drop cap.
            # We leave out its title, because it is already the subheadline.
            show_section(article_slides[i], show_title=False, drop_cap=True)
        else:
            show_section(article_slides[i])

        if i == middle and quote != "":
            show_pull_quote(quote)
        else:
            st.divider()


# ---------------------------------------------------------------------------
# Part 3: The main program
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Slides to News", layout="wide")

st.sidebar.title("Slides to News")

# Step 1: the user types their name for the byline.
name = st.sidebar.text_input("1. Type your name for the byline")
name = name.strip()

# Step 2: the user uploads their slides.
st.sidebar.write(
    "2. In Google Slides, choose **File > Download > Microsoft PowerPoint (.pptx)**, "
    "then upload the file here."
)
uploaded_file = st.sidebar.file_uploader("Upload your slides", type=["pptx"])


show_masthead()

# Only make the article once we have both a name and a file.
if name == "":
    show_message("Type your name in the sidebar so we can put it on your article.")
elif uploaded_file is None:
    show_message("Now upload a PowerPoint file in the sidebar to turn it into a newspaper article.")
else:
    # Reading the file can fail if it isn't really a PowerPoint file
    # (for example, a renamed photo or a broken download). "try" lets us
    # catch that problem and show a friendly message instead of crashing.
    try:
        slides = read_presentation(uploaded_file)
    except Exception:
        slides = None

    if slides is None:
        st.error(
            "Sorry, we couldn't read that file. Please make sure it is a PowerPoint (.pptx) file. "
            "In Google Slides, choose **File > Download > Microsoft PowerPoint (.pptx)**, "
            "then upload the file you get."
        )
    elif len(slides) == 0:
        st.error(
            "That PowerPoint file doesn't have any slides in it, so there's nothing to put in the paper. "
            "Add some slides and try again!"
        )
    else:
        show_article(slides, name)
