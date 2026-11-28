import base64
from datetime import datetime
import hashlib
import io
import openpyxl
from openpyxl.drawing.image import Image as XLImage
import pandas as pd
from PIL import Image as PILImage
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Camera, Voice & Multi-Image to Excel", layout="wide")
st.title("📷 + 🎙️ Live Capture to Excel")
st.caption("By Ibraheem - VI • Text and speech are optional—save with photos alone, text alone, or both.")

if "draft_images" not in st.session_state:
    st.session_state.draft_images = []
if "entries" not in st.session_state:
    st.session_state.entries = []
if "note_text" not in st.session_state:
    st.session_state.note_text = ""
if "save_error" not in st.session_state:
    st.session_state.save_error = ""
if "last_cam_hash" not in st.session_state:
    st.session_state.last_cam_hash = ""
if "last_upload_hash" not in st.session_state:
    st.session_state.last_upload_hash = ""

# Pick up spoken text sent from the iframe via query param 'voice_note'
incoming_voice = st.query_params.get("voice_note", "").strip()
if incoming_voice:
    existing = st.session_state.get("note_text", "").strip()
    st.session_state.note_text = f"{existing} {incoming_voice}".strip() if existing else incoming_voice
    # Clear query param so reruns don't duplicate the text
    st.query_params.pop("voice_note", None)


def add_image_bytes(img_bytes: bytes):
    pil_img = PILImage.open(io.BytesIO(img_bytes)).convert("RGB")
    pil_img.thumbnail((480, 360))
    buf = io.BytesIO()
    pil_img.save(buf, format="JPEG", quality=80)
    st.session_state.draft_images.append(buf.getvalue())


def bytes_to_data_uri(img_bytes: bytes) -> str:
    b64 = base64.b64encode(img_bytes).decode("ascii")
    return f"data:image/jpeg;base64,{b64}"


def handle_save_entry():
    clean_note = st.session_state.get("note_text", "").strip()
    if not clean_note and not st.session_state.draft_images:
        st.session_state.save_error = "Add at least one image or some optional text before saving."
        return

    st.session_state.save_error = ""
    st.session_state.entries.append({
        "id": len(st.session_state.entries) + 1,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "notes": clean_note,
        "images": list(st.session_state.draft_images),
    })
    st.session_state.note_text = ""
    st.session_state.draft_images = []
    st.session_state.last_cam_hash = ""
    st.session_state.last_upload_hash = ""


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


col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Camera & Multiple Images")
    cam_photo = st.camera_input("Take a photo")
    if cam_photo is not None:
        raw_cam = cam_photo.getvalue()
        cam_hash = hashlib.md5(raw_cam).hexdigest()
        if cam_hash != st.session_state.last_cam_hash:
            add_image_bytes(raw_cam)
            st.session_state.last_cam_hash = cam_hash

    uploaded_files = st.file_uploader(
        "Or upload multiple images",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
    )
    if uploaded_files:
        combined = b"".join(f.getvalue() for f in uploaded_files)
        up_hash = hashlib.md5(combined).hexdigest()
        if up_hash != st.session_state.last_upload_hash:
            for f in uploaded_files:
                add_image_bytes(f.getvalue())
            st.session_state.last_upload_hash = up_hash

    st.info(f"Draft images ready for this row: **{len(st.session_state.draft_images)}**")
    if st.session_state.draft_images:
        st.image(st.session_state.draft_images, width=110)
        if st.button("Clear Draft Images"):
            st.session_state.draft_images = []
            st.session_state.last_cam_hash = ""
            st.session_state.last_upload_hash = ""
            st.rerun()

with col2:
    st.subheader("2. Optional Voice-to-Text & Notes")

    components.html(
        """
        <div style="font-family: system-ui, sans-serif; border: 1px solid #cbd5e1; border-radius: 8px; padding: 12px; background: #f8fafc;">
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:8px;">
            <button id="recBtn" type="button" style="padding:8px 14px; border:none; border-radius:6px; background:#2563eb; color:#fff; font-weight:600; cursor:pointer;">
              🎙️ Start Dictation
            </button>
            <button id="sendBtn" type="button" style="padding:8px 12px; border:none; border-radius:6px; background:#0f766e; color:#fff; font-weight:600; cursor:pointer;">
              ⚡ Send to Notes
            </button>
            <button id="clearSpeechBtn" type="button" style="padding:8px 12px; border:1px solid #cbd5e1; border-radius:6px; background:#fff; color:#475569; cursor:pointer;">
              Clear
            </button>
            <span id="speechStatus" style="font-size:12px; color:#475569;">Idle</span>
          </div>
          <textarea id="speechBox" rows="2" placeholder="Speak here—then tap Send to Notes (or Stop)..." style="width:100%; box-sizing:border-box; padding:8px; border:1px solid #cbd5e1; border-radius:6px; font-size:14px; background:#fff;"></textarea>
        </div>
        <script>
          const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
          const recBtn = document.getElementById('recBtn');
          const sendBtn = document.getElementById('sendBtn');
          const clearBtn = document.getElementById('clearSpeechBtn');
          const statusEl = document.getElementById('speechStatus');
          const boxEl = document.getElementById('speechBox');

          let rec = null;
          let listening = false;
          let finalizedText = '';

          function pushToStreamlitNotes() {
            const text = boxEl.value.trim();
            if (!text) return;
            try {
              const parentUrl = new URL(window.parent.location.href);
              parentUrl.searchParams.set('voice_note', text);
              window.parent.location.assign(parentUrl.toString());
            } catch (err) {
              statusEl.textContent = 'Could not auto-send; select & copy text.';
            }
          }

          if (!SpeechRec) {
            statusEl.textContent = 'Voice API unsupported here; type directly in Notes.';
            recBtn.disabled = true;
          } else {
            rec = new SpeechRec();
            rec.continuous = true;
            rec.interimResults = true;
            rec.lang = 'en-US';

            rec.onstart = () => {
              listening = true;
              finalizedText = boxEl.value.trim() ? boxEl.value.trim() + ' ' : '';
              recBtn.textContent = '🛑 Stop Dictation';
              recBtn.style.background = '#dc2626';
              statusEl.textContent = 'Listening...';
            };

            rec.onresult = (event) => {
              let interim = '';
              for (let i = event.resultIndex; i < event.results.length; i++) {
                const t = event.results[i][0].transcript;
                if (event.results[i].isFinal) {
                  finalizedText += t + ' ';
                } else {
                  interim += t;
                }
              }
              boxEl.value = (finalizedText + interim).trim();
            };

            rec.onerror = (e) => {
              statusEl.textContent = 'Error: ' + e.error;
            };

            rec.onend = () => {
              listening = false;
              recBtn.textContent = '🎙️ Start Dictation';
              recBtn.style.background = '#2563eb';
              statusEl.textContent = 'Stopped';
              if (boxEl.value.trim()) {
                pushToStreamlitNotes();
              }
            };

            recBtn.onclick = () => {
              if (listening) rec.stop();
              else rec.start();
            };
          }

          sendBtn.onclick = () => {
            if (listening && rec) rec.stop();
            pushToStreamlitNotes();
          };

          clearBtn.onclick = () => {
            finalizedText = '';
            boxEl.value = '';
            statusEl.textContent = 'Cleared';
          };
        </script>
        """,
        height=145,
    )

    st.text_area(
        "Notes (optional — leave blank to save images only)",
        key="note_text",
        height=120,
    )

    st.button(
        "➕ Save Entry to Live Sheet",
        type="primary",
        on_click=handle_save_entry,
    )
    if st.session_state.save_error:
        st.error(st.session_state.save_error)

st.divider()
st.subheader(f"3. Live Sheet Window ({len(st.session_state.entries)} rows)")

if st.session_state.entries:
    max_imgs = max((len(e["images"]) for e in st.session_state.entries), default=1)

    html_rows = []
    headers_html = "".join(
        f"<th>{h}</th>"
        for h in ["ID", "Timestamp", "Notes"] + [f"Image {i + 1}" for i in range(max_imgs)]
    )
    for e in st.session_state.entries:
        img_cells = []
        for idx in range(max_imgs):
            if idx < len(e["images"]):
                uri = bytes_to_data_uri(e["images"][idx])
                img_cells.append(
                    f'<td><img src="{uri}" style="width:120px;height:90px;object-fit:cover;border-radius:4px;" /></td>'
                )
            else:
                img_cells.append("<td>—</td>")
        notes_escaped = (
            (e["notes"] or "—")
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace("\n", "<br>")
        )
        html_rows.append(
            f"<tr><td>{e['id']}</td><td>{e['timestamp']}</td><td>{notes_escaped}</td>{''.join(img_cells)}</tr>"
        )

    st.markdown(
        f"""
        <div style="overflow-x:auto;">
          <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
              <tr style="background:#f1f5f9;text-align:left;">{headers_html}</tr>
            </thead>
            <tbody>{''.join(html_rows)}</tbody>
          </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

    df_summary = pd.DataFrame([
        {
            "ID": e["id"],
            "Timestamp": e["timestamp"],
            "Notes": e["notes"],
            "Images Count": len(e["images"]),
        }
        for e in st.session_state.entries
    ])
    st.caption("Tabular Summary")
    st.dataframe(df_summary, use_container_width=True, hide_index=True)

    st.subheader("4. Export to Excel (.xlsx)")
    excel_data = build_excel_bytes(st.session_state.entries)
    st.download_button(
        label="📥 Download Excel (.xlsx)",
        data=excel_data,
        file_name=f"live_capture_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
else:
    st.info("No entries yet. Capture photos (with or without optional text/speech) to see rows appear live here.")