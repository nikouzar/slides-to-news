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


# ---------------------------------------------------------------------------
# Part 2: Showing the newspaper page
# ---------------------------------------------------------------------------

# A little CSS to make the page look like a newspaper.
NEWSPAPER_STYLE = """
<style>
.masthead {
    font-family: "Old English Text MT", "UnifrakturMaguntia", Georgia, serif;
    font-size: 3.5em;
    text-align: center;
    margin-bottom: 0;
}
.dateline {
    font-family: Georgia, serif;
    text-align: center;
    border-top: 3px double black;
    border-bottom: 3px double black;
    padding: 4px;
    margin-bottom: 20px;
}
.headline {
    font-family: Georgia, "Times New Roman", serif;
    font-size: 2.8em;
    font-weight: bold;
    text-align: center;
    line-height: 1.1;
}
.byline {
    font-family: Georgia, serif;
    font-style: italic;
    text-align: center;
    margin-bottom: 20px;
}
.article {
    font-family: Georgia, "Times New Roman", serif;
    font-size: 1.05em;
    text-align: justify;
    margin-bottom: 1em;
}
.subhead {
    font-family: Georgia, serif;
    font-weight: bold;
    font-size: 1.3em;
}
</style>
"""


def show_text(paragraphs):
    """Show a list of paragraphs in newspaper style."""
    for paragraph in paragraphs:
        # html.escape makes characters like < and > show up correctly.
        st.markdown(f'<div class="article">{html.escape(paragraph)}</div>', unsafe_allow_html=True)


def show_section(slide):
    """Show one slide as one section of the article.

    The text is split into a left column and a right column,
    and the slide's images go in the middle column between them.
    """
    if slide["title"] != "":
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
        show_text(left_text)
    with right:
        show_text(right_text)


def show_article(slides, byline):
    """Show the whole newspaper page."""
    today = datetime.date.today().strftime("%A, %B %d, %Y")

    st.markdown(NEWSPAPER_STYLE, unsafe_allow_html=True)
    st.markdown('<div class="masthead">The Daily Slide</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="dateline">{today}</div>', unsafe_allow_html=True)

    # The first slide's title is the headline.
    headline = slides[0]["title"]
    if headline == "":
        headline = "Untitled Story"
    st.markdown(f'<div class="headline">{html.escape(headline)}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="byline">By {html.escape(byline)}</div>', unsafe_allow_html=True)

    # The first slide's pictures (if any) go right under the headline.
    for image in slides[0]["images"]:
        st.image(image, width="stretch")

    # Every other slide becomes a section of the article.
    for slide in slides[1:]:
        show_section(slide)
        st.divider()


# ---------------------------------------------------------------------------
# Part 3: The main program
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Slides to News", layout="wide")

st.sidebar.title("Slides to News")
st.sidebar.write(
    "In Google Slides, choose **File > Download > Microsoft PowerPoint (.pptx)**, "
    "then upload the file here."
)
uploaded_file = st.sidebar.file_uploader("Upload your slides", type=["pptx"])

if uploaded_file is None:
    st.title("Slides to News")
    st.write("Upload a PowerPoint file in the sidebar to turn it into a newspaper article.")
else:
    slides = read_presentation(uploaded_file)

    if len(slides) == 0:
        st.error("That file has no slides in it.")
    else:
        # Use the text under the title on the first slide (the subtitle) as the
        # byline, but let the user change it.
        first_slide_text = slides[0]["text"]
        if len(first_slide_text) > 0:
            default_byline = first_slide_text[0]
        else:
            default_byline = "Staff Writer"
        byline = st.sidebar.text_input("Byline", default_byline)

        show_article(slides, byline)
