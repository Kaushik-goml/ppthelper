
import cv2
import mediapipe as mp
import pyautogui
import webbrowser
import subprocess
import os
import sys
import time
import urllib.request


try:
    import tkinter as tk
    from tkinter import filedialog
    HAS_TK = True
except ImportError:
    HAS_TK = False


MODEL_PATH = 'hand_landmarker.task'
MODEL_URL  = (
    'https://storage.googleapis.com/mediapipe-models/'
    'hand_landmarker/hand_landmarker/float16/latest/hand_landmarker.task'
)

# How many consecutive frames a gesture must be held before it fires
HOLD_FRAMES = 30

# Cooldown in seconds after an action fires (prevents instant re-trigger
# when you hold the gesture longer than HOLD_FRAMES)
ACTION_COOLDOWN = 1.5

# Tracks the PowerPoint subprocess so we can manage it
_ppt_process = None

# Global path set after file picker — used by focus_powerpoint()
PPTX_PATH = ""

# =============================================================================
# STEP 1: Model Download
# =============================================================================

def download_model_if_needed():
    """Download hand_landmarker.task if it doesn't exist."""
    if not os.path.exists(MODEL_PATH):
        print("[INFO] Downloading hand_landmarker.task model ...")
        urllib.request.urlretrieve(MODEL_URL, MODEL_PATH)
        print("[INFO] Download complete.")
    else:
        print("[INFO] Model file found.")

# =============================================================================
# STEP 2: PPT File Selection
# =============================================================================

def pick_pptx_file():
    """
    Determine which .pptx file to use.
    Priority: command-line argument → file picker dialog → error.
    """
    # 1. Command-line argument
    if len(sys.argv) > 1:
        path = sys.argv[1]
        if os.path.exists(path):
            return path
        else:
            print(f"[ERROR] File not found: {path}")
            sys.exit(1)

    # 2. Tkinter file picker
    if HAS_TK:
        print("[INFO] No file specified — opening file picker ...")
        root = tk.Tk()
        root.withdraw()           # Hide the tiny root window
        root.wm_attributes('-topmost', True)
        path = filedialog.askopenfilename(
            title="Select your PowerPoint file",
            filetypes=[("PowerPoint Files", "*.pptx *.ppt"), ("All Files", "*.*")]
        )
        root.destroy()
        if path:
            return path

    print("[ERROR] No .pptx file provided.")
    print("Usage: python kaushik_ppt_controller.py \"C:\\path\\to\\file.pptx\"")
    sys.exit(1)

# =============================================================================
# STEP 3: Open PowerPoint
# =============================================================================

def open_presentation(pptx_path):
    """
    Open the .pptx file in PowerPoint (or the default OS handler).
    Returns the subprocess handle.
    """
    global _ppt_process
    print(f"[INFO] Opening: {pptx_path}")

    # Windows: use 'start' to open with the default app (PowerPoint)
    _ppt_process = subprocess.Popen(
        ['cmd', '/c', 'start', '', pptx_path],
        shell=False
    )
    # Give PowerPoint time to open before we start sending key commands
    time.sleep(3)
    print("[INFO] PowerPoint should now be open.")

# =============================================================================
# STEP 4: MediaPipe Setup
# =============================================================================

def create_hand_landmarker():
    """Create and return a MediaPipe HandLandmarker in IMAGE mode."""
    BaseOptions        = mp.tasks.BaseOptions
    HandLandmarker     = mp.tasks.vision.HandLandmarker
    HandLandmarkerOpts = mp.tasks.vision.HandLandmarkerOptions
    VisionRunningMode  = mp.tasks.vision.RunningMode

    options = HandLandmarkerOpts(
        base_options=BaseOptions(model_asset_path=MODEL_PATH),
        running_mode=VisionRunningMode.IMAGE,
        num_hands=1
    )
    return HandLandmarker.create_from_options(options)

# =============================================================================
# STEP 5: Finger Counting
# =============================================================================

def fingers_up(landmarks, frame_w, frame_h):
    """
    Count raised fingers from hand landmarks.

    Returns:
        finger_count (int) : raised non-thumb fingers (0–4)
        thumb_up    (int)  : 1 if thumb is raised, else 0
    """
    lm = [[int(l.x * frame_w), int(l.y * frame_h)] for l in landmarks]

    # Thumb: horizontal comparison on mirrored feed
    thumb_up = 1 if lm[4][0] < lm[3][0] else 0

    # Index, Middle, Ring, Pinky: vertical comparison
    finger_count = sum(
        1 for tip in [8, 12, 16, 20] if lm[tip][1] < lm[tip - 2][1]
    )
    return finger_count, thumb_up

# =============================================================================
# STEP 6: Action Functions
# =============================================================================

def next_slide():
    """Go to the next slide — sends Right Arrow to the active window."""
    print("[ACTION] Next slide →")
    pyautogui.press('right')

def prev_slide():
    """Go to the previous slide — sends Left Arrow."""
    print("[ACTION] Previous slide ←")
    pyautogui.press('left')

def start_presentation():
    """Start slideshow from the beginning — sends F5."""
    print("[ACTION] Starting presentation (F5)")
    pyautogui.press('f5')

def open_chatgpt():
    """Open ChatGPT in the default browser."""
    print("[ACTION] Opening ChatGPT")
    webbrowser.open_new_tab('https://chat.openai.com')

def exit_presentation():
    """Exit fullscreen slideshow — sends Escape."""
    print("[ACTION] Exiting presentation (Escape)")
    pyautogui.press('escape')

def blank_screen():
    """Toggle black screen in PowerPoint — sends 'B'."""
    print("[ACTION] Toggling blank screen (B)")
    pyautogui.press('b')

# =============================================================================
# STEP 7: Gesture → Action Map
# =============================================================================

#  gesture_label : (action_fn,         status_text,              color_BGR)
GESTURE_MAP = {
    "1":    (next_slide,          "Next Slide →",           (  0, 255, 100)),
    "2":    (prev_slide,          "← Prev Slide",           (100, 200, 255)),
    "3":    (start_presentation,  "Starting Presentation",  (255, 200,   0)),
    "4":    (open_chatgpt,        "Opening ChatGPT",        (255, 150,   0)),
    "5":    (exit_presentation,   "Exiting Slideshow",      (  0,   0, 255)),
    "fist": (blank_screen,        "Black Screen",           ( 80,  80,  80)),
}

# =============================================================================
# STEP 8: Draw Landmarks
# =============================================================================

def draw_landmarks(frame, hand_landmarks, w, h):
    """Draw green dots on every detected landmark."""
    for lm in hand_landmarks:
        cv2.circle(frame, (int(lm.x * w), int(lm.y * h)), 5, (0, 255, 0), cv2.FILLED)

# =============================================================================
# STEP 9: Overlay Helpers
# =============================================================================

def draw_hud(frame, pptx_name):
    """Draw the top instruction bar and file name."""
    h, w = frame.shape[:2]

    # Semi-transparent dark bar at top
    overlay = frame.copy()
    cv2.rectangle(overlay, (0, 0), (w, 50), (20, 20, 20), -1)
    cv2.addWeighted(overlay, 0.6, frame, 0.4, 0, frame)

    cv2.putText(frame,
        "1=Next  2=Prev  3=Start  4=ChatGPT  5=Exit  Fist=Black",
        (10, 20), cv2.FONT_HERSHEY_SIMPLEX, 0.48, (220, 220, 220), 1)

    cv2.putText(frame,
        f"PPT: {pptx_name}",
        (10, 42), cv2.FONT_HERSHEY_SIMPLEX, 0.4, (150, 220, 255), 1)

def draw_progress_bar(frame, gesture_hold):
    """Draw a hold-progress bar at the bottom of the frame."""
    h, w = frame.shape[:2]
    bar_max  = w - 20
    bar_fill = int(min(gesture_hold / HOLD_FRAMES, 1.0) * bar_max)

    cv2.rectangle(frame, (10, h - 20), (w - 10, h - 8), (40, 40, 40), -1)
    if bar_fill > 0:
        color = (0, 255, 150) if gesture_hold < HOLD_FRAMES else (0, 200, 255)
        cv2.rectangle(frame, (10, h - 20), (10 + bar_fill, h - 8), color, -1)
    cv2.putText(frame, "Hold to trigger",
        (10, h - 24), cv2.FONT_HERSHEY_SIMPLEX, 0.38, (120, 120, 120), 1)

# =============================================================================
# STEP 10: Main Loop
# =============================================================================

def main():
    download_model_if_needed()

    global PPTX_PATH
    pptx_path = pick_pptx_file()
    PPTX_PATH = pptx_path
    pptx_name = os.path.basename(pptx_path)

    open_presentation(pptx_path)

    landmarker = create_hand_landmarker()

    cap = cv2.VideoCapture(0)
    if not cap.isOpened():
        print("[ERROR] Cannot open webcam.")
        return

    # --- State ---
    gesture_hold    = 0
    current_gesture = ""
    last_triggered  = ""
    last_action_time = 0.0      # Timestamp of last fired action

    # Make the webcam window small and always on top (bottom-right corner)
    cv2.namedWindow("Gesture Cam", cv2.WINDOW_NORMAL)
    cv2.resizeWindow("Gesture Cam", 320, 240)
    cv2.moveWindow("Gesture Cam", 1580, 800)          # bottom-right; adjust to your screen
    cv2.setWindowProperty("Gesture Cam", cv2.WND_PROP_TOPMOST, 1)

    print("[INFO] Gesture controller running. Press 'q' to quit.")

    while True:
        success, frame = cap.read()
        if not success:
            break

        frame = cv2.flip(frame, 1)
        h, w, _ = frame.shape

        # --- MediaPipe detection ---
        rgb   = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        mp_img = mp.Image(image_format=mp.ImageFormat.SRGB, data=rgb)
        result = landmarker.detect(mp_img)

        # --- HUD ---
        draw_hud(frame, pptx_name)

        if result.hand_landmarks:
            for hand in result.hand_landmarks:
                draw_landmarks(frame, hand, w, h)

                finger_count, thumb = fingers_up(hand, w, h)

                # --- Classify gesture ---
                if finger_count == 0 and thumb == 0:
                    gesture = "fist"
                elif finger_count == 4 and thumb == 1:
                    gesture = "5"
                elif finger_count == 5:
                    gesture = "5"
                else:
                    gesture = str(finger_count)

                # --- Display finger info ---
                cv2.putText(frame,
                    f"Fingers: {finger_count}   Gesture: {gesture}",
                    (10, 75),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.7, (255, 255, 255), 2)

                # --- Hold tracking ---
                if gesture == current_gesture:
                    gesture_hold += 1
                else:
                    current_gesture = gesture
                    gesture_hold    = 0
                    last_triggered  = ""

                # --- Fire action ---
                now = time.time()
                cooldown_ok = (now - last_action_time) >= ACTION_COOLDOWN
                if (gesture_hold >= HOLD_FRAMES
                        and last_triggered != gesture
                        and cooldown_ok
                        and gesture in GESTURE_MAP):
                    last_triggered   = gesture
                    last_action_time = now
                    action_fn, _, _  = GESTURE_MAP[gesture]
                    action_fn()

                # --- Status label ---
                if gesture in GESTURE_MAP and gesture_hold >= HOLD_FRAMES:
                    _, label, color = GESTURE_MAP[gesture]
                    # Background pill
                    (tw, th), _ = cv2.getTextSize(label, cv2.FONT_HERSHEY_SIMPLEX, 1.1, 3)
                    cv2.rectangle(frame, (8, 88), (18 + tw, 120), (20, 20, 20), -1)
                    cv2.putText(frame, label,
                        (12, 115),
                        cv2.FONT_HERSHEY_SIMPLEX, 1.1, color, 3)

                draw_progress_bar(frame, gesture_hold)

        else:
            # No hand → reset
            gesture_hold    = 0
            current_gesture = ""
            last_triggered  = ""

            cv2.putText(frame, "Show your hand to the camera",
                (10, 75),
                cv2.FONT_HERSHEY_SIMPLEX, 0.65, (100, 100, 100), 2)
            draw_progress_bar(frame, 0)

        # Resize to a small floating window so it doesn't distract the audience
        small = cv2.resize(frame, (320, 240))
        cv2.imshow("Gesture Cam", small)

        if cv2.waitKey(1) & 0xFF == ord('q'):
            break

    cap.release()
    cv2.destroyAllWindows()
    landmarker.close()
    print("[INFO] Session ended.")


if __name__ == "__main__":
    main()