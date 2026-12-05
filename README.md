# Slides to News

A small Streamlit app that turns a Google Slides deck into a newspaper-style article.

1. In Google Slides, choose **File > Download > Microsoft PowerPoint (.pptx)**.
2. Upload the `.pptx` file in the app's sidebar.

The first slide's title becomes the headline and its subtitle becomes the byline.
Each later slide becomes a section: its text is split into two columns with the
slide's images in between.

## Run it locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy

Push this repository to GitHub, then create a new app on
[Streamlit Community Cloud](https://share.streamlit.io) pointing at `app.py`.
