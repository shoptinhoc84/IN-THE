def trim_outer_white_border(img: np.ndarray, threshold: int = 238) -> np.ndarray:
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    # Bỏ qua vùng viền siêu mỏng ở rìa scan (1%) rồi tìm vùng có nội dung thật
    h, w = img.shape[:2]
    mask = gray < threshold
    ys, xs = np.where(mask)
    if len(xs) == 0 or len(ys) == 0:
        return img
    x1 = max(0, int(xs.min()))
    y1 = max(0, int(ys.min()))
    x2 = min(w, int(xs.max()) + 1)
    y2 = min(h, int(ys.max()) + 1)
    if (x2 - x1) > w * 0.45 and (y2 - y1) > h * 0.45:
        return img[y1:y2, x1:x2]
    return img

def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=608,
    target_h_px=912,
    auto_trim_scan=True,
    face_center=True,
    cover_fill=True,
) -> Image.Image:
    img = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)

    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        if found is not None:
            c, (x, y, bw, bh) = found
            rect = cv2.minAreaRect(c)
            (_, _), (rw, rh), angle = rect
            skew = angle if rw < rh else angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90

            DESKEW_THRESHOLD_DEG = 0.8
            if DESKEW_THRESHOLD_DEG < abs(skew) <= 25.0:
                img = rotate_image_white_bg(img, skew)
                found2 = detect_inner_photo_rect(img)
                if found2 is not None:
                    _, (x, y, bw, bh) = found2
                else:
                    found = None

            if found is not None:
                h, w = img.shape[:2]
                pad_x = int(bw * 0.02)
                pad_y = int(bh * 0.02)
                x1 = max(0, x + pad_x)
                y1 = max(0, y + pad_y)
                x2 = min(w, x + bw - pad_x)
                y2 = min(h, y + bh - pad_y)
                if (x2 - x1) > 60 and (y2 - y1) > 60:
                    img = img[y1:y2, x1:x2]

        img = trim_outer_white_border(img)

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)

    if cover_fill:
        # Phóng to/cắt kiểu cover để phủ kín khung, tránh hở lề trắng
        src_ratio = cw / float(max(ch, 1))
        if src_ratio > target_ratio:
            crop_h = ch
            crop_w = int(round(crop_h * target_ratio))
        else:
            crop_w = cw
            crop_h = int(round(crop_w / target_ratio))

        cx, cy = cw / 2.0, ch * 0.45
        if face_center:
            face_cascade = load_face_cascade()
            if face_cascade is not None:
                f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                faces = face_cascade.detectMultiScale(
                    f_gray, scaleFactor=1.1, minNeighbors=5, minSize=(int(cw * 0.14), int(ch * 0.14))
                )
                if len(faces) > 0:
                    fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])
                    cx = fx + fw / 2.0
                    cy = fy + fh * 0.45

        x1 = int(np.clip(cx - crop_w / 2.0, 0, max(0, cw - crop_w)))
        y1 = int(np.clip(cy - crop_h * 0.40, 0, max(0, ch - crop_h)))
        cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
    else:
        cropped = img

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB))
