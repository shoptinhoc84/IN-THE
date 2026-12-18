def _rect_skew_angle_deg(contour: np.ndarray):
    rect = cv2.minAreaRect(contour)
    (cx, cy), (rw, rh), angle = rect
    if rw < 20 or rh < 20:
        return None, 0.0

    area_c = cv2.contourArea(contour)
    area_r = rw * rh
    fill_ratio = area_c / max(area_r, 1.0)
    if fill_ratio < 0.85:
        return None, fill_ratio

    aspect = min(rw, rh) / max(rw, rh)
    if not (0.52 <= aspect <= 0.88):
        return None, fill_ratio

    box = cv2.boxPoints(rect)
    # Tìm cạnh dài nhất để tính góc nghiêng so với trục đứng/ngang
    edges = []
    for i in range(4):
        dx = box[(i + 1) % 4][0] - box[i][0]
        dy = box[(i + 1) % 4][1] - box[i][1]
        length = float(np.hypot(dx, dy))
        ang = float(np.degrees(np.arctan2(dy, dx)))
        edges.append((length, ang))
    edges.sort(key=lambda x: x[0], reverse=True)
    _, long_ang = edges[0]

    # Quy đổi góc cạnh dài nhất về độ lệch so với phương đứng (±90°) hoặc ngang (0°)
    if abs(long_ang) > 45.0:
        skew = long_ang - 90.0 if long_ang > 0 else long_ang + 90.0
    else:
        skew = long_ang

    return skew, fill_ratio


def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=608,
    target_h_px=912,
    auto_trim_scan=True,
    face_center=True,
    cover_fill=True,
    allow_deskew=False,
) -> Image.Image:
    img = cv2.cvtColor(np.array(pil_img.convert("RGB")), cv2.COLOR_RGB2BGR)

    if auto_trim_scan:
        found = detect_inner_photo_rect(img)
        if found is not None:
            c, (x, y, bw, bh) = found

            if allow_deskew:
                skew, _ = _rect_skew_angle_deg(c)
                if skew is not None and 3.0 <= abs(skew) <= 12.0:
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
                x1, y1 = max(0, x + pad_x), max(0, y + pad_y)
                x2, y2 = min(w, x + bw - pad_x), min(h, y + bh - pad_y)
                if (x2 - x1) > 60 and (y2 - y1) > 60:
                    img = img[y1:y2, x1:x1 + (x2 - x1)]

        img = trim_outer_white_border(img)

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)

    if cover_fill:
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
