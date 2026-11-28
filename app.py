import io
from datetime import datetime
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage
import streamlit as st

# Optional non-AI speech library: pip install SpeechRecognition pocketsphinx
try:
    import speech_recognition as sr
    HAS_SR = True
except ImportError:
    HAS_SR = False

st.set_page_config(page_title="Camera, Voice & Multi-Image to Excel", layout="wide")
st.title("📷 + 🎙️ Capture to Excel (Streamlit)")

if "draft_images" not in st.session_state:
    st.session_state.draft_images = []
if "entries" not in st.session_state:
    st.session_state.entries = []
if "note_text" not in st.session_state:
    st.session_state.note_text = ""


def transcribe_wav_non_ai(wav_bytes: bytes) -> str:
    """Basic non-AI attempt using PocketSphinx if installed."""
    if not HAS_SR or not wav_bytes:
        return ""
    recognizer = sr.Recognizer()
    with sr.AudioFile(io.BytesIO(wav_bytes)) as source:
        audio_data = recognizer.record(source)
    try:
        # Offline non-neural PocketSphinx engine (basic accuracy, English acoustic model)
        return recognizer.recognize_sphinx(audio_data)
    except Exception:
        return ""


def add_image_bytes(img_bytes: bytes):
    pil_img = PILImage.open(io.BytesIO(img_bytes)).convert("RGB")
    pil_img.thumbnail((480, 360))
    buf = io.BytesIO()
    pil_img.save(buf, format="JPEG", quality=80)
    st.session_state.draft_images.append(buf.getvalue())


col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Camera & Multiple Images")
    cam_photo = st.camera_input("Take a photo")
    if cam_photo is not None and st.button("Add Camera Photo to Entry"):
        add_image_bytes(cam_photo.getvalue())
        st.success("Camera photo added.")

    uploaded_files = st.file_uploader(
        "Or upload multiple images",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
    )
    if uploaded_files and st.button("Add Uploaded Images to Entry"):
        for f in uploaded_files:
            add_image_bytes(f.getvalue())
        st.success(f"Added {len(uploaded_files)} image(s).")

    if st.session_state.draft_images:
        st.caption(f"Pending images for this entry: {len(st.session_state.draft_images)}")
        st.image(st.session_state.draft_images, width=120)
        if st.button("Clear Pending Images"):
            st.session_state.draft_images = []
            st.rerun()

with col2:
    st.subheader("2. Audio to Text & Notes")
    audio_file = st.audio_input("Record voice note")
    if audio_file is not None and st.button("Convert Audio to Text"):
        transcript = transcribe_wav_non_ai(audio_file.getvalue())
        if transcript:
            st.session_state.note_text = (
                f"{st.session_state.note_text} {transcript}".strip()
            )
            st.rerun()
        else:
            st.warning(
                "Could not transcribe audio cleanly without AI. Type or edit notes below."
            )

    st.session_state.note_text = st.text_area(
        "Notes (editable)",
        value=st.session_state.note_text,
        height=130,
    )

    if st.button("➕ Save Entry to Table", type="primary"):
        if not st.session_state.note_text.strip() and not st.session_state.draft_images:
            st.error("Add text or at least one image first.")
        else:
            st.session_state.entries.append({
                "id": len(st.session_state.entries) + 1,
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "notes": st.session_state.note_text.strip(),
                "images": list(st.session_state.draft_images),
            })
            st.session_state.note_text = ""
            st.session_state.draft_images = []
            st.rerun()


def build_excel_bytes(entries: list) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Captured Entries"

    max_imgs = max((len(e["images"]) for e in entries), default=1)
    headers = ["ID", "Timestamp", "Notes"] + [f"Image {i + 1}" for i in range(max_imgs)]
    ws.append(headers)

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 45
    for idx in range(max_imgs):
        col_letter = openpyxl.utils.get_column_letter(4 + idx)
        ws.column_dimensions[col_letter].width = 24

    for row_offset, entry in enumerate(entries, start=2):
        ws.cell(row=row_offset, column=1, value=entry["id"])
        ws.cell(row=row_offset, column=2, value=entry["timestamp"])
        note_cell = ws.cell(row=row_offset, column=3, value=entry["notes"])
        note_cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

        if entry["images"]:
            ws.row_dimensions[row_offset].height = 115

        for img_idx, img_bytes in enumerate(entry["images"]):
            img_stream = io.BytesIO(img_bytes)
            xl_img = XLImage(img_stream)
            xl_img.width = 150
            xl_img.height = 112
            col_letter = openpyxl.utils.get_column_letter(4 + img_idx)
            ws.add_image(xl_img, f"{col_letter}{row_offset}")

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


st.divider()
st.subheader(f"3. Recorded Entries ({len(st.session_state.entries)})")

for entry in st.session_state.entries:
    st.markdown(f"**#{entry['id']}** — *{entry['timestamp']}*")
    st.write(entry["notes"] or "_(No text notes)_")
    if entry["images"]:
        st.image(entry["images"], width=120)

if st.session_state.entries:
    excel_data = build_excel_bytes(st.session_state.entries)
    st.download_button(
        label="📥 Download Excel (.xlsx)",
        data=excel_data,
        file_name=f"streamlit_capture_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )