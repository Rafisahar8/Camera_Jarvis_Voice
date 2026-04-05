import cv2
import mediapipe as mp
from mediapipe.tasks import python as mp_python
from mediapipe.tasks.python import vision as mp_vision
from mediapipe.tasks.python.vision import HandLandmarkerOptions, HandLandmarker
import numpy as np
import threading
import time
import urllib.request
import os
import win32com.client

# Gesture
ACTIONS = {
    "Mengangkat_Telapak_Tangan": "Hallo Semua",
    "mengangkat_satu_jari":      "Namaku Rafi",
    "mengangkat_dua_jari":       "Jurusan Teknik Informatika",
    "Jempol_Ke_Atas":            "Terimakasih",
}

# Download model
MODEL_PATH = "hand_landmarker.task"
MODEL_URL  = "https://storage.googleapis.com/mediapipe-models/hand_landmarker/hand_landmarker/float16/1/hand_landmarker.task"

def ensure_model():
    if not os.path.exists(MODEL_PATH):
        print("Downloading hand_landmarker.task (~8MB) ...")
        urllib.request.urlretrieve(MODEL_URL, MODEL_PATH)
        print("Download selesai.")
    else:
        print("Model sudah ada, skip download.")

# ── Speaker: tiap panggil speak_async → spawn thread baru, langsung speak ────────
_speak_thread = None

def speak_async(text):
    global _speak_thread
    # Kalau thread lama masih jalan, biarkan — thread baru akan override via SAPI flag
    def _do_speak(t):
        try:
            spk = win32com.client.Dispatch("SAPI.SpVoice")
            spk.Volume = 100
            spk.Rate   = 0
            # Flag 3 = SVSFlagsAsync(1) | SVSFPurgeBeforeSpeak(2)
            spk.Speak(t, 3)
            spk.WaitUntilDone(-1)
        except Exception as e:
            print("TTS error:", e)

    _speak_thread = threading.Thread(target=_do_speak, args=(text,), daemon=True)
    _speak_thread.start()

# ── Deteksi gesture ──────────────────────────────────────────────────────────────
def fingers_state(lm):
    thumb  = lm[4].x  < lm[3].x
    index  = lm[8].y  < lm[6].y
    middle = lm[12].y < lm[10].y
    ring   = lm[16].y < lm[14].y
    pinky  = lm[20].y < lm[18].y
    return dict(thumb=thumb, index=index, middle=middle, ring=ring, pinky=pinky)

def detect_gesture(lm):
    f = fingers_state(lm)
    if f["thumb"] and not f["index"] and not f["middle"] and not f["ring"] and not f["pinky"]:
        return "Jempol_Ke_Atas"
    if f["index"] and not f["thumb"] and not f["middle"] and not f["ring"] and not f["pinky"]:
        return "mengangkat_satu_jari"
    if f["index"] and f["middle"] and not f["thumb"] and not f["ring"] and not f["pinky"]:
        return "mengangkat_dua_jari"
    if f["index"] and f["middle"] and f["ring"] and f["pinky"]:
        return "Mengangkat_Telapak_Tangan"
    return ""

# ── Landmark ─────────────────────────────────────────────────────────────────────
HAND_CONNECTIONS = [
    (0,1),(1,2),(2,3),(3,4),
    (0,5),(5,6),(6,7),(7,8),
    (5,9),(9,10),(10,11),(11,12),
    (9,13),(13,14),(14,15),(15,16),
    (13,17),(17,18),(18,19),(19,20),
    (0,17),
]

def draw_landmarks_manual(frame, lm_list, h, w):
    pts = [(int(lm.x * w), int(lm.y * h)) for lm in lm_list]
    for a, b in HAND_CONNECTIONS:
        cv2.line(frame, pts[a], pts[b], (0, 200, 255), 2)
    for p in pts:
        cv2.circle(frame, p, 5, (255, 255, 255), -1)
        cv2.circle(frame, p, 5, (0, 150, 255),  1)

# ── HUD ──────────────────────────────────────────────────────────────────────────
def draw_hud(frame, gesture_name, action_text, detected):
    h, w = frame.shape[:2]
    if action_text:
        (tw, th), _ = cv2.getTextSize(action_text, cv2.FONT_HERSHEY_SIMPLEX, 1.4, 3)
        cv2.rectangle(frame, (30, 55), (30 + tw + 20, 55 + th + 24), (0, 0, 0), -1)
        cv2.putText(frame, action_text, (40, 90 + th // 2),
                    cv2.FONT_HERSHEY_SIMPLEX, 1.4, (0, 255, 120), 3)
    if gesture_name:
        label = gesture_name.replace("_", " ")
        cv2.putText(frame, f"[{label}]", (40, 130),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.6, (0, 200, 255), 2)
    status_text  = f"Status: {'Detected' if detected else 'Idle'}"
    status_color = (100, 255, 100) if detected else (180, 180, 180)
    cv2.rectangle(frame, (8, h - 48), (300, h - 8), (0, 0, 0), -1)
    cv2.putText(frame, status_text, (16, h - 18),
                cv2.FONT_HERSHEY_SIMPLEX, 0.7, status_color, 2)
    return frame

# ── Main ──────────────────────────────────────────────────────────────────────────
def main():
    ensure_model()

    base_options = mp_python.BaseOptions(model_asset_path=MODEL_PATH)
    options = HandLandmarkerOptions(
        base_options=base_options,
        num_hands=1,
        min_hand_detection_confidence=0.6,
        min_hand_presence_confidence=0.5,
        min_tracking_confidence=0.5,
        running_mode=mp_vision.RunningMode.IMAGE,
    )
    landmarker = HandLandmarker.create_from_options(options)

    cap = cv2.VideoCapture(0)
    cap.set(cv2.CAP_PROP_FRAME_WIDTH,  640)
    cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
    if not cap.isOpened():
        print("Tidak dapat membuka webcam.")
        return

    HOLD_SECONDS   = 3.0
    REPEAT_SECONDS = 3.0

    last_action_time = 0.0
    current_gesture  = ""
    current_action   = ""
    prev_gesture     = ""
    last_voice_times = {}

    print("Kamera aktif. Tekan 'q' untuk keluar.")

    while True:
        ret, frame = cap.read()
        if not ret:
            break

        frame = cv2.flip(frame, 1)
        h, w, _ = frame.shape
        now = time.time()

        if now - last_action_time > HOLD_SECONDS:
            current_gesture = ""
            current_action  = ""

        detected_this_frame = ""

        rgb      = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        mp_image = mp.Image(image_format=mp.ImageFormat.SRGB, data=rgb)
        result   = landmarker.detect(mp_image)

        if result.hand_landmarks:
            for hand_lm in result.hand_landmarks:
                draw_landmarks_manual(frame, hand_lm, h, w)
                g = detect_gesture(hand_lm)
                if g:
                    detected_this_frame = g
                    break

            if detected_this_frame:
                current_gesture  = detected_this_frame
                current_action   = ACTIONS[detected_this_frame]
                last_action_time = now

                gesture_changed = detected_this_frame != prev_gesture
                time_ok = now - last_voice_times.get(detected_this_frame, 0) > REPEAT_SECONDS

                if gesture_changed or time_ok:
                    print(f"[SPEAK] {ACTIONS[detected_this_frame]}")  # debug
                    speak_async(ACTIONS[detected_this_frame])
                    last_voice_times[detected_this_frame] = now

        prev_gesture = detected_this_frame

        frame = draw_hud(frame, current_gesture, current_action, bool(detected_this_frame))
        cv2.imshow("Gesture JARVIS HUD", frame)

        if cv2.waitKey(1) & 0xFF == ord('q'):
            break

    cap.release()
    cv2.destroyAllWindows()
    landmarker.close()

if __name__ == "__main__":
    main()