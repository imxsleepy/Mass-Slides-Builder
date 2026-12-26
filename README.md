# Mass Slides Builder

A lightweight Streamlit web app that converts weekly church hymn documents (`.docx` or `.pdf`) into ready-to-project PowerPoint decks (`.pptx`). It updates only the designated hymn sections inside a base Mass template while leaving every static slide, image, prayer, and section divider untouched.

## Features
- **Section-Aware Replacement:** Updates only the 12 dynamic PowerPoint sections (`Entrance`, `Penitential`, `Gloria`, `Responsorial Psalm`, `Alleluia`, `Offertory`, `Hosanna`, `Proclamation`, `Lord's Prayer`, `Lamb of God`, `Communion`, and `Recessional`) directly via PowerPoint's XML structure (`p14:sectionLst`).
- **Smart Lyric Pagination:** Measures text bounding boxes so slides fit large **Arial Black** text cleanly without orphan lines, dangling words, or awkward mid-verse splits.
- **Automatic Bold Chorus Detection:** Detects choruses/responses marked in **bold** (or prefixed with `Ch:`, `Chorus:`, `Refrain:`, or `Response:`), keeps their first appearance in place, and automatically repeats them after every subsequent verse.
- **Document Cleanup:** Automatically strips section headers, date titles, and inline prefixes (`Ch:`, `V1:`, etc.) while fixing stray margin line wraps.
- **Built-In Template:** Loads `base_mass.pptx` by default so volunteers only need to upload the weekly `.docx` or `.pdf`.
- **Interactive Preview:** Edit auto-chunked slides directly in the browser before downloading the final `.pptx`.

## How to Use (Online)
1. Open the deployed Streamlit app link.
2. Upload the weekly hymn sheet (`.docx` or `.pdf`).
3. Review the matched sections and slide previews (toggle auto-repeat chorus or tweak any line breaks if needed).
4. Click **Generate & Download** to get the updated `.pptx`.

## Running Locally
1. Clone or download this repository.
2. Install the dependencies:
   ```bash
   python -m pip install -r requirements.txt
