def trim_outer_scan_frame(img: np.ndarray, max_ratio: float = 0.22) -> np.ndarray:
    """Gọt sạch viền trắng giấy scan và vạch kẻ đen/đỏ/xám mỏng sát 4 mép."""
    out = img
    for _ in range(2):
        h, w = out.shape[:2]
        if h < 100 or w < 80:
            break

        gray = cv2.cvtColor(out, cv2.COLOR_BGR2GRAY)
        max_h = int(h * max_ratio)
        max_w = int(w * max_ratio)

        def is_outer_junk(line: np.ndarray) -> bool:
            mean_val = float(np.mean(line))
            std_val = float(np.std(line))
            if mean_val > 242 and std_val < 16:
                return True
            if mean_val < 205 and float(np.mean(line < 175)) > 0.30:
                return True
            return False

        top = 0
        while top < max_h and is_outer_junk(gray[top, :]):
            top += 1

        bottom = h
        while (h - bottom) < max_h and is_outer_junk(gray[bottom - 1, :]):
            bottom -= 1

        left = 0
        while left < max_w and is_outer_junk(gray[:, left]):
            left += 1

        right = w
        while (w - right) < max_w and is_outer_junk(gray[:, right - 1]):
            right -= 1

        if top > 0:
            top = min(max_h, top + 2)
        if bottom < h:
            bottom = max(h - max_h, bottom - 2)
        if left > 0:
            left = min(max_w, left + 2)
        if right < w:
            right = max(w - max_w, right - 2)

        if (right - left) > int(w * 0.62) and (bottom - top) > int(h * 0.62):
            if top == 0 and bottom == h and left == 0 and right == w:
                break
            out = out[top:bottom, left:right]
        else:
            break
    return out


def detect_main_scanned_card(img: np.ndarray):
    """
    Tìm khung ảnh thẻ chính nằm trên tờ giấy scan.
    Ưu tiên khung: đúng 4 góc gần chữ nhật, tỷ lệ ảnh thẻ 3x4, diện tích 30%-88%, nằm gần tâm ảnh
    (loại bỏ mép ảnh kế bên và chữ 'Kính...').
    """
    h, w = img.shape[:2]
    img_area = float(max(w * h, 1))
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    edges = cv2.Canny(blur, 30, 110)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, kernel, iterations=2)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    best = None
    best_score = -1.0

    for c in contours:
        area = cv2.contourArea(c)
        ratio = area / img_area
        if not (0.28 < ratio < 0.88):
            continue

        rect = cv2.minAreaRect(c)
        (rcx, rcy), (rw, rh), angle = rect
        if rw < 50 or rh < 50:
            continue

        w_box, h_box = (rw, rh) if rw < rh else (rh, rw)
        aspect = w_box / float(max(h_box, 1))
        if not (0.58 < aspect < 0.88):
            continue

        rect_area = rw * rh
        fill_ratio = area / float(max(rect_area, 1))
        if fill_ratio < 0.82:
            continue

        # Điểm ưu tiên: khung lớn + nằm gần giữa ảnh
        dist_center = np.hypot((rcx - w / 2.0) / w, (rcy - h / 2.0) / h)
        score = ratio - 0.5 * dist_center
        if score > best_score:
            best_score = score
            skew = angle if rw < rh else angle + 90
            if skew > 45:
                skew -= 90
            elif skew < -45:
                skew += 90
            best = (rect, skew, cv2.boundingRect(c))
    return best


def auto_straighten_and_crop(
    pil_img: Image.Image,
    target_w_px=584,
    target_h_px=876,
    auto_trim_scan=True,
    auto_straighten_eyes=False,
    face_center=True,
    face_scale=2.45,
    smart_straight_only=True,
    face_offset_x=0.0
):
    work_img = pil_img.convert("RGB")
    if max(work_img.size) > MAX_IMAGE_SIDE:
        work_img = work_img.copy()
        work_img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)

    img = cv2.cvtColor(np.array(work_img), cv2.COLOR_RGB2BGR)
    h, w = img.shape[:2]
    mode_parts = []

    # 1. Nếu là ảnh scan có khung -> nắn thẳng khung + cắt gọn loại bỏ viền/chữ 'Kính...'
    if auto_trim_scan:
        found = detect_main_scanned_card(img)
        if found is not None:
            rect, skew, (bx, by, bw, bh) = found
            if 1.0 <= abs(skew) <= 15.0:
                img = rotate_image_white_bg(img, skew)
                mode_parts.append(f"nắn khung {skew:+.1f}°")
                found2 = detect_main_scanned_card(img)
                if found2 is not None:
                    _, _, (bx, by, bw, bh) = found2

            pad_x = int(bw * 0.025)
            pad_y = int(bh * 0.025)
            x1 = max(0, bx + pad_x)
            y1 = max(0, by + pad_y)
            x2 = min(img.shape[1], bx + bw - pad_x)
            y2 = min(img.shape[0], by + bh - pad_y)
            if (x2 - x1) > 80 and (y2 - y1) > 80:
                img = img[y1:y2, x1:x2]
                mode_parts.append("cắt khung scan")

            img = trim_outer_scan_frame(img, max_ratio=0.10)

    ch, cw = img.shape[:2]
    target_ratio = target_w_px / float(target_h_px)
    cropped = None

    # 2. Căn khuôn mặt đều nhau theo tỷ lệ chuẩn ảnh thẻ
    if face_center:
        face_cascade = get_cached_face_cascade()
        eye_cascade = get_cached_eye_cascade()
        if face_cascade is not None:
            f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            faces = face_cascade.detectMultiScale(
                f_gray,
                scaleFactor=1.08,
                minNeighbors=3,
                minSize=(int(cw * 0.14), int(ch * 0.14))
            )
            if len(faces) > 0:
                fx, fy, fw, fh = max(faces, key=lambda f: f[2] * f[3])

                if auto_straighten_eyes and eye_cascade is not None:
                    roi_gray = f_gray[fy:fy + int(fh * 0.65), fx:fx + fw]
                    eyes = eye_cascade.detectMultiScale(roi_gray, scaleFactor=1.1, minNeighbors=5)
                    if len(eyes) >= 2:
                        eyes = sorted(eyes, key=lambda e: e[2] * e[3], reverse=True)[:2]
                        e1, e2 = sorted(eyes, key=lambda e: e[0])
                        c1 = (fx + e1[0] + e1[2] / 2.0, fy + e1[1] + e1[3] / 2.0)
                        c2 = (fx + e2[0] + e2[2] / 2.0, fy + e2[1] + e2[3] / 2.0)
                        dx = c2[0] - c1[0]
                        dy = c2[1] - c1[1]
                        if dx > fw * 0.2:
                            skew_eye = np.degrees(np.arctan2(dy, dx))
                            min_angle = 1.5 if smart_straight_only else 0.6
                            if min_angle <= abs(skew_eye) <= 10.0:
                                img = rotate_image_white_bg(img, skew_eye)
                                mode_parts.append(f"nắn mắt {skew_eye:+.1f}°")
                                f_gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                                faces2 = face_cascade.detectMultiScale(
                                    f_gray,
                                    scaleFactor=1.08,
                                    minNeighbors=3,
                                    minSize=(int(cw * 0.14), int(ch * 0.14))
                                )
                                if len(faces2) > 0:
                                    fx, fy, fw, fh = max(faces2, key=lambda f: f[2] * f[3])

                face_cx = fx + fw / 2.0
                face_cy = fy + fh * 0.45

                crop_h = int(fh * face_scale)
                crop_w = int(crop_h * target_ratio)

                x1 = int(round(face_cx - crop_w / 2.0))
                y1 = int(round(face_cy - crop_h * 0.44))
                x2 = x1 + crop_w
                y2 = y1 + crop_h

                pad_left = max(0, -x1)
                pad_top = max(0, -y1)
                pad_right = max(0, x2 - cw)
                pad_bottom = max(0, y2 - ch)

                if pad_left or pad_top or pad_right or pad_bottom:
                    padded = cv2.copyMakeBorder(
                        img, pad_top, pad_bottom, pad_left, pad_right,
                        borderType=cv2.BORDER_CONSTANT,
                        value=(255, 255, 255)
                    )
                    cropped = padded[y1 + pad_top:y2 + pad_top, x1 + pad_left:x2 + pad_left]
                else:
                    cropped = img[y1:y2, x1:x2]
                mode_parts.append("căn mặt")

    # 3. Fallback khi không nhận diện được mặt
    if cropped is None:
        if cw / float(ch) > target_ratio:
            crop_h = ch
            crop_w = int(crop_h * target_ratio)
        else:
            crop_w = cw
            crop_h = int(crop_w / target_ratio)

        x1 = int(np.clip((cw - crop_w) / 2.0, 0, max(0, cw - crop_w)))
        y1 = int(np.clip((ch - crop_h) / 2.0, 0, max(0, ch - crop_h)))
        cropped = img[y1:y1 + crop_h, x1:x1 + crop_w]
        mode_parts.append("cắt giữa giữ nguyên")

    resized = cv2.resize(cropped, (target_w_px, target_h_px), interpolation=cv2.INTER_LANCZOS4)

    if abs(float(face_offset_x)) > 0.001:
        shift_px = int(round((float(face_offset_x) / 100.0) * target_w_px))
        if shift_px != 0:
            M = np.float32([[1, 0, shift_px], [0, 1, 0]])
            resized = cv2.warpAffine(
                resized, M, (target_w_px, target_h_px),
                flags=cv2.INTER_CUBIC,
                borderMode=cv2.BORDER_CONSTANT,
                borderValue=(255, 255, 255)
            )
        mode_parts.append(f"căn ngang {face_offset_x:+.0f}%")

    label = ", ".join(mode_parts) if mode_parts else "giữ nguyên"
    return Image.fromarray(cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)), label
