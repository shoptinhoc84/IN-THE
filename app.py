@st.cache_resource
def get_cached_face_cascade():
    return load_face_cascade()

@st.cache_data(show_spinner=False)
def cached_crop_image(img_bytes: bytes, target_w_px: int, target_h_px: int, auto_trim_scan: bool, face_center: bool) -> bytes:
    pil = Image.open(io.BytesIO(img_bytes))
    out_pil = auto_straighten_and_crop(
        pil,
        target_w_px=target_w_px,
        target_h_px=target_h_px,
        auto_trim_scan=auto_trim_scan,
        face_center=face_center,
    )
    buf = io.BytesIO()
    out_pil.save(buf, format="JPEG", quality=92)
    return buf.getvalue()
