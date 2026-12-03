# --- Setup & imports ---
import os
import sys
import platform

IS_MAC = sys.platform == "darwin"
IS_WINDOWS = sys.platform.startswith("win")

# Windows consoles often default to a non-UTF-8 code page; make printing safe.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# Windows display scaling (125%, 150%, ...) can make a fullscreen PsychoPy window the
# wrong size or offset. Declaring the process DPI-aware prevents that.
if IS_WINDOWS:
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)  # per-monitor aware (Win 8.1+)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()       # fallback (Win 7+)
    except Exception:
        pass

# Qt setup (used by the participant-ID dialog). Must run BEFORE any PsychoPy/Qt import.
# Don't force a Qt platform: Qt picks "cocoa" on macOS by itself, and forcing it
# fails when Qt can't locate its plugin folder (common in pip/conda environments).
os.environ.pop("QT_QPA_PLATFORM", None)

def _point_qt_to_plugins():
    """Tell Qt where its plugins live inside the installed PyQt package."""
    import importlib.util
    for pkg, qt_sub in (("PyQt6", "Qt6"), ("PyQt5", "Qt5"), ("PyQt5", "Qt")):
        spec = importlib.util.find_spec(pkg)
        if spec is None or not spec.submodule_search_locations:
            continue
        plugins = os.path.join(list(spec.submodule_search_locations)[0], qt_sub, "plugins")
        platforms = os.path.join(plugins, "platforms")
        if os.path.isdir(platforms):
            os.environ["QT_PLUGIN_PATH"] = plugins
            os.environ["QT_QPA_PLATFORM_PLUGIN_PATH"] = platforms
            return

if IS_MAC or IS_WINDOWS:
    try:
        _point_qt_to_plugins()
    except Exception:
        pass

# Run from the script's own folder so relative paths (stimuli, icons, data folder)
# resolve correctly no matter how the script is launched on macOS or Windows
# (PsychoPy Coder/Runner, Terminal/Command Prompt, double-click, etc.).
# os.path.join is used for every path, so Windows backslashes are handled.
try:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
except NameError:  # e.g. pasted into an interactive shell
    SCRIPT_DIR = os.getcwd()
os.chdir(SCRIPT_DIR)

# ==========================================================================
# WHERE DATA IS SAVED: change this one line to save somewhere else.
# Each participant gets their own subfolder inside DATA_DIR.
# Examples:
#   DATA_DIR = "/Users/hannahgao/Documents/experiment_data"        # Mac
#   DATA_DIR = r"C:\Users\hannah\Documents\experiment_data"      # Windows (keep the r)
# Default: a "participant_data" folder next to this script.
DATA_DIR = os.path.join(SCRIPT_DIR, "participant_data")
# ==========================================================================

# Audio backend must be set BEFORE importing psychopy.sound.
# 'ptb' (Psychtoolbox) is PsychoPy's recommended, low-latency backend on both macOS
# and Windows; the others are fallbacks if it isn't available.
from psychopy import prefs
prefs.hardware['audioLib'] = ['ptb', 'sounddevice', 'pyo', 'pygame']
prefs.hardware['audioDevice'] = 'default'  # use the computer's current system output device

import random
import traceback
import pandas as pd
import numpy as np

# Saving to .xlsx needs openpyxl; fail early with a clear message instead of
# losing data at the first save.
try:
    import openpyxl  # noqa: F401
except ImportError:
    sys.exit("Missing package 'openpyxl'. Install it with:  pip install openpyxl")

from psychopy import visual, core, event, sound, gui

from psychopy import logging
logging.console.setLevel(logging.ERROR)  # suppresses certain warnings
import warnings
warnings.filterwarnings("ignore", message="elementwise comparison failed")

print(f"Running on {platform.system()} {platform.release()} | Python {platform.python_version()}")
print(f"Working directory: {SCRIPT_DIR}")

WINDOWS_RESERVED_NAMES = {"CON", "PRN", "AUX", "NUL",
                          *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}

def safe_excel_path(path):
    """On Windows, an .xlsx that is open in Excel is locked and can't be overwritten.
    If `path` is locked, return a timestamped alternative so data is never lost."""
    if not os.path.exists(path):
        return path
    try:
        with open(path, "a"):
            pass
        return path
    except PermissionError:
        import time
        root, ext = os.path.splitext(path)
        alt = f"{root}_{time.strftime('%Y%m%d-%H%M%S')}{ext}"
        print(f"'{os.path.basename(path)}' is open in another program; saving to '{os.path.basename(alt)}' instead.")
        return alt

# === Collect participant ID and set up directories before anything else ===
def get_participant_id():
    """Ask for the participant ID with a PsychoPy dialog (works when launched from
    PsychoPy on macOS, where typing into the console via input() can hang).
    Falls back to the terminal if no GUI dialog is available."""
    participant_id = ""
    while not participant_id:
        try:
            info = {"Participant ID": ""}
            dlg = gui.DlgFromDict(info, title="Experiment", sortKeys=False)
            if not dlg.OK:
                print("Cancelled by user.")
                core.quit()
            participant_id = str(info["Participant ID"]).strip()
        except Exception as e:
            print(f"GUI dialog unavailable ({e}); using terminal input.")
            participant_id = input("Enter Participant ID: ").strip()

        # Keep the ID safe to use as a folder name on macOS and Windows
        # (no slashes, colons, etc., and not a reserved Windows name like CON or NUL)
        participant_id = "".join(c for c in participant_id if c.isalnum() or c in "-_")
        if participant_id.upper() in WINDOWS_RESERVED_NAMES:
            print(f"'{participant_id}' can't be used as a folder name on Windows; please enter another ID.")
            participant_id = ""

    # Create participant data folder if it doesn't exist
    participant_folder = os.path.join(DATA_DIR, participant_id)
    if not os.path.exists(participant_folder):
        os.makedirs(participant_folder)
    else:
        # Always overwrite existing data
        for file in [f for f in os.listdir(participant_folder) if os.path.isfile(os.path.join(participant_folder, f))]:
            try:
                os.remove(os.path.join(participant_folder, file))
            except PermissionError:
                # On Windows a file can't be deleted while it's open (e.g. in Excel)
                print(f"Could not delete '{file}' (is it open in Excel?). Close it and restart.")
                core.quit()

    return participant_id

# === Instruction helper ===
def show_instructions(text, key_list):
    """Display instructions and wait for a key in key_list. Returns the key pressed (or 's' if pressed)."""
    instr = visual.TextStim(win, text=text, color="lightgrey", height=0.06, wrapWidth=1.6)
    while True:
        instr.draw()
        win.flip()
        keys = event.waitKeys(keyList=key_list + ["escape", "s"])
        if "escape" in keys:
            win.close()
            core.quit()
        if "s" in keys:
            return "s"
        if keys:
            return keys[0]

# === Non-negative values for ISI and ITI helper function ===

# Make Gaussian Distrubution of Fixation Durations
mean_ITI = 0.5
sd_ITI = 0.2
n_ITI = 150

mean_ISI = 0.5
sd_ISI = 0.2
n_ISI = 150

def sample_non_negative_normal(mean, std, size):
    samples = np.random.normal(mean, std, size)
    while np.any(samples < 0):  # Re-sample until no negative values
        samples[samples < 0] = np.random.normal(mean, std, np.sum(samples < 0))
    return samples

interTrialPause = sample_non_negative_normal(mean_ITI, sd_ITI, n_ITI)
interStimulusPause = sample_non_negative_normal(mean_ISI, sd_ISI, n_ISI)

# === Save helpers ===
def save_free_pairings_to_excel(filename):
    """Save participant_data['free_pairings'] to ./participant_data/<ID>/<filename>"""
    participant_folder = os.path.join(DATA_DIR, participant_data["participant_id"])
    os.makedirs(participant_folder, exist_ok=True)
    df = pd.DataFrame(participant_data.get("free_pairings", []))
    excel_filename = safe_excel_path(os.path.join(participant_folder, filename))
    df.to_excel(excel_filename, index=False)
    print(f"Free pairings data saved to {excel_filename}")

def save_crossmodal_with_feedback_to_excel():
    participant_folder = os.path.join(DATA_DIR, participant_data["participant_id"])
    os.makedirs(participant_folder, exist_ok=True)
    excel_filename = safe_excel_path(os.path.join(participant_folder, "crossmodal_wf_log.xlsx"))
    
    df = pd.DataFrame(participant_data.get("crossmodal_wf_log", []))
    pause_df = pd.DataFrame(participant_data.get("crossmodal_pause_durations", []))
    skips_df = pd.DataFrame(participant_data.get("crossmodal_skips", []),
                            columns=["phase", "skipped_at_trial"])

    with pd.ExcelWriter(excel_filename, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="trial_log", index=False)
        pause_df.to_excel(writer, sheet_name="pause_summary", index=False)
        skips_df.to_excel(writer, sheet_name="skips", index=False)
        pd.DataFrame(participant_data.get("crossmodal_difficulty_summary", [])).to_excel(
            writer, sheet_name="difficulty_summary", index=False)

    print(f"Crossmodal with feedback data saved to {excel_filename}")

# === End-of-experiment survey ===
def run_end_survey():
    """Prompt participant for survey responses on the PsychoPy window and save to Excel."""
    survey_questions = [
        "Which features of the shapes did you focus on to help with learning?",
        "Which features of the sounds did you focus on to help with learning?",
        "Were certain shape–sound pairings easier to remember than others? Why?",
        "Did you use any specific strategies to remember the pairings?",
        "Did you notice any patterns in the stimuli that helped you?",
        "How confident were you in your answers during the test section? Why?",
        "Did your strategy change across the sections? If so, how and why?",
        "What did you find most challenging about the task?",
        "Did you rely more on intuition or logic when making your choices?",
        "Did you imagine any associations (e.g., stories, categories) to help remember the pairs?",
        "Any additional comments about how you approached the task?",
    ]
    responses = []
    instr = visual.TextStim(
        win,
        text="End Survey\n\nType your answer and press ENTER to continue.\n(Use BACKSPACE to edit)",
        color="lightgrey",
        height=0.06,
        wrapWidth=1.6,
        pos=(0, 0.7)
    )
    question_stim = visual.TextStim(win, text="", color="white", height=0.055, wrapWidth=1.6, pos=(0, 0.3))
    answer_stim = visual.TextStim(win, text="", color="yellow", height=0.055, wrapWidth=1.6, pos=(0, -0.2))

    for q in survey_questions:
        answer = ""
        question_stim.text = q
        while True:
            instr.draw()
            question_stim.draw()
            answer_stim.text = answer + "|"
            answer_stim.draw()
            win.flip()
            keys = event.waitKeys()
            commit = False
            for key in keys:
                if key == "return":
                    responses.append(answer)
                    commit = True
                    break
                elif key == "backspace":
                    answer = answer[:-1]
                elif key == "space":
                    answer += " "
                elif key == "escape":
                    win.close()
                    core.quit()
                elif len(key) == 1:
                    answer += key
            if commit:
                break

    # Save responses to Excel
    try:
        df = pd.DataFrame({"question": survey_questions, "response": responses})
        participant_folder = os.path.join(DATA_DIR, participant_data["participant_id"])
        os.makedirs(participant_folder, exist_ok=True)
        excel_path = safe_excel_path(os.path.join(participant_folder, "end_survey.xlsx"))
        df.to_excel(excel_path, index=False)
        print(f"Survey responses saved to {excel_path}")
    except Exception as e:
        print(f"Could not save survey to Excel: {e}")

# === Advanced end of survey experiment ===
def run_end_survey_adv():    
    survey_questions = [
        "Which features of the shapes did you focus on to help with learning?",
        "Which features of the sounds did you focus on to help with learning?",
        "Were certain shape–sound pairings easier to remember than others? Why?",
        "Did you use any specific strategies to remember the pairings?",
        "Did you notice any patterns in the stimuli that helped you?",
        "How confident were you in your answers during the testing section? Why?",
        "Did your strategy change across the sections? If so, how and why?",
        "What did you find most challenging about the task?",
        "Did you rely more on intuition or logic when making your choices?",
        "Did you imagine any associations (e.g., stories, categories) to help remember the pairs?",
    ]
    
    title = visual.TextStim(win, text="End of Experiment Survey", pos=(0, 0.65), height=0.1, bold=True)
    qnum = visual.TextStim(win, text="", pos=(0, 0.52), height=0.06, color="#000000")
    qtext = visual.TextStim(win, text="", pos=(0, 0.40), height=0.08, wrapWidth=1.6)
    
    # TextBox2 may not be available in older PsychoPy versions; fall back to the simple text survey
    try:
        textbox = visual.TextBox2(
            win,
            text="",
            pos=(0, -0.2),
            units="norm",
            size=(1.6, 0.65),
            letterHeight=0.07,
            editable=True,
            color='black',
            )
    except Exception as e:
        print(f"TextBox2 failed to initialize ({e}); falling back to basic end-survey.")
        return run_end_survey()
    
    tb_border = visual.Rect(
        win, units="norm",
        width=1.6, height=0.65, pos=(0, -0.2),
        lineColor='white', lineWidth=2, fillColor="#C2C2C2"
        )

    # Buttons
    def button(label, center_pos):
        padding = (0.08, 0.035)
        w, h = padding[0] * 2.4, padding[1] * 2.4
        rect = visual.Rect(win, width=w, height=h, pos=center_pos, fillColor="#4C7BF1", lineColor=None, opacity=1)
        text = visual.TextStim(win, text=label, pos=center_pos, height=0.06, color="white")
        return rect, text
    
    # Makes the buttons
    back_rect, back_text = button("Back", (-0.15, -0.65))
    next_rect, next_text = button("Next", (0.15, -0.65))
    finish_rect, finish_text = button("Finish", (0.15, -0.65))
    esc_text = visual.TextStim(win, text="Press Esc to cancel", pos=(0, -0.82), height=0.06, color="white")

    mouse = event.Mouse(win=win)
    responses = ["" for _ in survey_questions]
    idx = 0
    nQ = len(survey_questions)

    # Restore text when moving between questions
    def load_q(i):
        qnum.text = f"Question {i+1} of {nQ}"
        qtext.text = survey_questions[i]
        textbox.editable = False
        textbox.setText(responses[i] or "")
        textbox.editable = True

    load_q(idx)

    while True:
        # --- Draw frame ---
        title.draw()
        qnum.draw()
        qtext.draw()
        tb_border.draw()
        textbox.draw()
        esc_text.draw()

        # draw correct buttons depending on position
        if idx > 0:
            back_rect.draw(); back_text.draw()
        if idx < nQ - 1:
            next_rect.draw(); next_text.draw()
        else:
            finish_rect.draw(); finish_text.draw()

        win.flip()
        
        if len(textbox.text) > 480:
            textbox.setText(textbox.text[:480])

        # Handle mouse clicks
        if mouse.getPressed()[0]:
            mpos = mouse.getPos()
            clicked = False

            # Back
            if idx > 0:
                if (abs(mpos[0] - back_rect.pos[0]) <= back_rect.width/2) and (abs(mpos[1] - back_rect.pos[1]) <= back_rect.height/2):
                    responses[idx] = textbox.text
                    idx -= 1
                    load_q(idx)
                    clicked = True

            # Next / Finish
            target_rect = next_rect if idx < nQ - 1 else finish_rect
            if (abs(mpos[0] - target_rect.pos[0]) <= target_rect.width/2) and (abs(mpos[1] - target_rect.pos[1]) <= target_rect.height/2):
                responses[idx] = textbox.text
                if idx < nQ - 1:
                    idx += 1
                    load_q(idx)
                else:
                    break
                clicked = True

            # Anti-sticky click: wait for release
            if clicked:
                while mouse.getPressed()[0]:
                    win.flip()

        # Handle keys
        keys = event.getKeys(modifiers=True, timeStamped=False)
        
        for k in keys:
            if isinstance(k, tuple):
                key, mods = k
            else:
                key, mods = k, []

            # Quit
            if key == "escape":
                if key == "escape":
                    textbox.editable = False
                    core.quit()
    # Finished
    textbox.editable = False
    try:
        df = pd.DataFrame({"question": survey_questions, "response": responses})
        participant_folder = os.path.join(DATA_DIR, participant_data["participant_id"])
        os.makedirs(participant_folder, exist_ok=True)
        excel_path = safe_excel_path(os.path.join(participant_folder, "end_survey.xlsx"))
        df.to_excel(excel_path, index=False)
        print(f"Survey responses saved to {excel_path}")
    except Exception as e:
        print(f"Could not save survey to Excel: {e}")

# === Response keys ===
# Top-row 1/0 and numpad 1/0 (Windows keyboards often have a numpad) both count.
RESPONSE_KEYS = ["1", "0", "num_1", "num_0"]
NUMPAD_TO_DIGIT = {"num_1": "1", "num_0": "0"}

# === Presentation timing constants ===
STIMULUS_DURATION = 1.0  # seconds, all shapes and sounds
FIXATION_DURATION = 0.5  # seconds, all fixations

# === Stimulus pair definitions ===
# Stimulus IDs in use (pairs 3, 5, 7, 9 removed)
STIM_IDS = [1, 2, 4, 6, 8, 10]

# Phase 1 (acquisition, trials 1–60): shape N <-> sound N
stimuli_pairs = [(f"shape_{i:02d}.png", f"sound_{i:02d}.wav") for i in STIM_IDS]

# Phase 2 (reversal, trials 61–120): pairs 1, 2, 4 unchanged;
# shape 6 -> sound 8, shape 8 -> sound 10, shape 10 -> sound 6
reversal_pairs = [
    ("shape_01.png", "sound_01.wav"),
    ("shape_02.png", "sound_02.wav"),
    ("shape_04.png", "sound_04.wav"),
    ("shape_06.png", "sound_08.wav"),
    ("shape_08.png", "sound_10.wav"),
    ("shape_10.png", "sound_06.wav"),
]

# Crossmodal trial counts
TOTAL_CROSSMODAL_TRIALS = 120
REVERSAL_TRIAL = 61  # 1-based trial number where the reversed pairings take effect
TRIALS_PER_PAIR_PER_PHASE = (REVERSAL_TRIAL - 1) // len(stimuli_pairs)  # 60 / 6 = 10

# === Preload all sound objects ===
def preload_sounds(audio_dir):
    sound_dict = {}
    for fname in sorted([f for f in os.listdir(audio_dir) if f.startswith("sound_") and f.endswith(".wav")]):
        sound_dict[fname] = sound.Sound(os.path.join(audio_dir, fname))
    return sound_dict

# === Free-pairing block (parameterized) ===
def free_pairings_block(intro_text, version):
    """
    Shows shapes on the top row and musical notes on the bottom row.
    Participant clicks a note to play it, then clicks a shape to pair them.
    Saves into participant_data['free_pairings'].
    """
    global participant_data
    participant_data["free_pairings"] = []

    # Use only the active stimuli (1, 2, 4, 6, 8, 10)
    shape_files = [f"shape_{i:02d}.png" for i in STIM_IDS]
    total_shape_files = shape_files

    tone_files = [f"sound_{i:02d}.wav" for i in STIM_IDS]

    # Randomize the order of shapes and tones for display only
    random.shuffle(total_shape_files)
    random.shuffle(tone_files)

    # Evenly space shapes and tones
    numshapes = len(total_shape_files)
    if version == "First":
        shapesrow1 = np.linspace(-0.9, 0.9, min(numshapes, 10))
        shapesrow2 = np.array([])  # no second row
    else:
        if numshapes % 2 == 0:
            shapesrow1 = np.linspace(-0.7, 0.7, numshapes // 2)
            shapesrow2 = np.linspace(-0.7, 0.7, numshapes // 2)
        else:
            shapesrow1 = np.linspace(-0.7, 0.7, (numshapes + 1) // 2)
            shapesrow2 = np.linspace(-0.7, 0.7, numshapes // 2)
    
    tone_positions = np.linspace(-0.9, 0.9, len(tone_files))

    shapes = []
    tones = []
    tone_sounds = {}
    
    if version == "First":
        RAISE_DY    = 0.07  # Distance to raise the tones by
        UNDER_SHAPE_DY = 0.30   # Distance under the shape to place the tone once paired   
    else:
        RAISE_DY    = 0.04 
        UNDER_SHAPE_DY = 0.22

    ANIM_ALPHA  = 0.35  # Speed value for movement animation

    for i, filename in enumerate(total_shape_files):
        if version == "First":
            pos = (shapesrow1[i], 0.4)
        else:
            if i < len(shapesrow1):
                pos = (shapesrow1[i], 0.6)
            else:
                pos = (shapesrow2[i - len(shapesrow1)], 0.1)

        stim = visual.ImageStim(
            win,
            image=os.path.join(image_dir, filename),
            pos=pos,
            size=(0.15, 0.25)
        )
        shapes.append({"stim": stim, "file": filename})

    for i, filename in enumerate(tone_files):
        home_pos = (tone_positions[i], -0.5)
        stim = visual.ImageStim(
            win,
            image="musical_note.png",  # icon for all tones
            pos=(tone_positions[i], -0.5),
            size=(0.1, 0.1)
        )
        tones.append({"stim": stim,
                      "file": filename,
                      "home_pos": home_pos,
                      "target_pos": home_pos,     # animate toward this position every frame
                      "paired_shape": None,       # file name of shape if paired
                      "pressed": False,           # Is the tone pressed
                      "times_clicked": 0
                      })
        tone_sounds[filename] = main_sounds[filename]

    def paired_pos(tone):
        # Base position for a paired tone
        shp_file = tone.get("paired_shape")
        if not shp_file:
            return tone["home_pos"]
        sx, sy = shape_by_file[shp_file]["stim"].pos
        return (sx, sy - UNDER_SHAPE_DY)

    def update_target(tone):
        # Set position to animate towards

        if tone["pressed"]: # if pressed and paired, raise, if unpaired, lower
            if tone["paired_shape"] is None:
                bx, by = tone["home_pos"]
                tone["target_pos"] = (bx, by + RAISE_DY)
            else:
                bx, by = paired_pos(tone)
                tone["target_pos"] = (bx, by - RAISE_DY)
        else:
            if tone["paired_shape"] is None: # if unpaired, go home, if paired, go under shape
                tone["target_pos"] = tone["home_pos"]
            else:
                tone["target_pos"] = paired_pos(tone)

    def set_pressed(tone, value: bool):
        tone["pressed"] = bool(value)
        update_target(tone)

    def move_tone_under_shape(tone, shape):
        # Pair and place under shape (not pressed)
        tone["paired_shape"] = shape["file"]
        set_pressed(tone, False)

    def send_home(tone):
        # Unpair and go home (not pressed)
        tone["paired_shape"] = None
        set_pressed(tone, False)

    mouse = event.Mouse(visible=True)
    selected_tone = None
    mouse_was_pressed = False

    shape_pairings = {}  # pairing states
    tone_by_file = {t["file"]: t for t in tones}
    shape_by_file = {s["file"]: s for s in shapes}

    # Intro instructions
    instr_result = show_instructions(intro_text, ["space"])
    if instr_result == "s":
        return "skip"

    while True:

        for t in tones: # Animate shape movement
            update_target(t)
            x, y = t["stim"].pos
            tx, ty = t["target_pos"]
            if (abs(tx - x) > 1e-4) or (abs(ty - y) > 1e-4):
                t["stim"].pos = (x + ANIM_ALPHA * (tx - x),
                                y + ANIM_ALPHA * (ty - y))

        for shape in shapes: # draw shapes and sounds
            shape["stim"].draw()
        for tone in tones:
            tone["stim"].draw()

        if all(tone["paired_shape"] is not None for tone in tones): # if all tones are paired, allow participant to move on
            ready_msg = visual.TextStim(
                win,
                text="All sounds paired – press SPACEBAR to continue",
                color="lightgrey",
                height=0.05,
                pos=(0, -0.85)
            )
            ready_msg.draw()

        win.flip()
        
        mouse_pressed, _, _ = mouse.getPressed()
        clicked_now = mouse_pressed and not mouse_was_pressed
        
        if clicked_now:
            tone_clicked = next((t for t in tones if t["stim"].contains(mouse)), None)

            if tone_clicked is not None:
                for t in tones: # stop any sounds and play the clicked tone
                    tone_sounds[t["file"]].stop()
                tone_sounds[tone_clicked["file"]].play()
                tone_clicked["times_clicked"] += 1

                for t in tones: # unpress all other tones
                    if t is tone_clicked:
                        continue
                    set_pressed(t, False)

                set_pressed(tone_clicked, True) # press clicked tone
                selected_tone = tone_clicked # Update the selected tone

            elif selected_tone is not None:
                # Check if a shape was clicked
                clicked_shape = next((s for s in shapes if s["stim"].contains(mouse)), None)

                if clicked_shape is not None:
                    shape_file = clicked_shape["file"]
                    tone_file  = selected_tone["file"]

                    # if shape already had a tone, send that old tone home
                    if shape_file in shape_pairings:
                        old_tone_file = shape_pairings[shape_file]
                        old_tone = tone_by_file[old_tone_file]
                        send_home(old_tone)
                        del shape_pairings[shape_file]

                    # if shape already has a tone, send old tone back home
                    for shp, tfile in list(shape_pairings.items()):
                        if tfile == tone_file:
                            del shape_pairings[shp]
                            break

                    # move selected tone under shape
                    move_tone_under_shape(selected_tone, clicked_shape)
                    shape_pairings[shape_file] = tone_file
            
                    selected_tone = None

                elif selected_tone is not None:
                    set_pressed(selected_tone, False)
                    selected_tone = None

        mouse_was_pressed = mouse_pressed

        keys = event.getKeys(keyList=["escape", "space", "s"])
        if "escape" in keys:
            win.close(); core.quit()
        elif "s" in keys:
            return "skip"
        elif "space" in keys and all(tone["paired_shape"] is not None for tone in tones):
            break

    # Record pairings
    for tone in tones:
        if "paired_shape" in tone:
            sound_index = int(tone["file"].split('_')[1].split('.')[0])            
            shape_label = tone["paired_shape"].split('_')[1].split('.')[0]
            shape_index = float(shape_label.replace('p', '.'))
            participant_data["free_pairings"].append({
                "tone_file": tone["file"],
                "shape_file": tone["paired_shape"],
                "sound_index": sound_index,
                "shape_index": shape_index,
                "tone_pos": tone["home_pos"],
                "shape_pos": next(s["stim"].pos for s in shapes if s["file"] == tone["paired_shape"]),
                "Times_Tone_Clicked": tone["times_clicked"]
            })

    print("Pairings recorded:", participant_data["free_pairings"])
    win.flip()
    return 'done'

# === Helper function for caluclating difficylty of a crossmodal trial ===
def crossWF_calc_trial_diff(sound1,sound2):
    idx1 = int(sound1.split('_')[1].split('.')[0])
    idx2 = int(sound2.split('_')[1].split('.')[0])
    difficulty = 9 - abs(idx1 - idx2)
    return difficulty

# === Helper for making crossmodal with feedback trials (exact difficulty balancing) ===
# Target average difficulty per shape per phase. With sounds 1,2,4,6,8,10 the only way to
# use every wrong sound at least once for EVERY shape is an average between 4.6 and 4.8,
# so each shape is planned as close to 4.7 as its available wrong sounds allow.
TARGET_MEAN_DIFFICULTY = 4.7

def _compositions(n, k):
    """All ways to split n trials across k wrong sounds (tuples of counts)."""
    if k == 1:
        yield (n,)
        return
    for i in range(n + 1):
        for rest in _compositions(n - i, k - 1):
            yield (i,) + rest

def plan_incorrect_tones(correct_tone, available_tones, n_trials, target_mean=TARGET_MEAN_DIFFICULTY):
    """Return the list of n_trials wrong sounds for one shape, chosen deterministically so that:
       1) every wrong sound is used at least once (when n_trials allows),
       2) the average difficulty is as close as possible to target_mean,
       3) wrong sounds are used as evenly as possible.
    No random trial-and-error, so the target is never silently missed."""
    diffs = [crossWF_calc_trial_diff(correct_tone, t) for t in available_tones]
    target_sum = target_mean * n_trials
    min_each = 1 if n_trials >= len(available_tones) else 0
    even = n_trials / len(available_tones)
    best_key, best_counts = None, None
    for counts in _compositions(n_trials, len(available_tones)):
        if min(counts) < min_each:
            continue
        total = sum(c * d for c, d in zip(counts, diffs))
        key = (abs(total - target_sum),                    # closest to target difficulty
               sum((c - even) ** 2 for c in counts),        # most even use of wrong sounds
               -total)                                      # tie-break: slightly harder
        if best_key is None or key < best_key:
            best_key, best_counts = key, counts
    tones = []
    for tone, count in zip(available_tones, best_counts):
        tones += [tone] * count
    return tones

def split_by_order(correct_tone, incorrect_tones):
    """Split wrong sounds into congruent-first / congruent-second halves with equal
    (or near-equal) difficulty: sort by difficulty, then deal out in a snake order."""
    ordered = sorted(incorrect_tones, key=lambda t: crossWF_calc_trial_diff(correct_tone, t))
    first, second = [], []
    for i, tone in enumerate(ordered):
        (first if i % 4 in (0, 3) else second).append(tone)
    return first, second

# === Crossmodal with feedback ===
def crossmodal_with_feedback():
    global participant_data
    participant_data["task order"] = "active"
    participant_data["crossmodal_wf_log"] = []
    participant_data["crossmodal_pause_durations"] = []
    participant_data["crossmodal_difficulty_summary"] = []
    event.clearEvents()

    print("Starting Crossmodal with feedback...")

    instruction_result = show_instructions(
        "INSTRUCTIONS – Learning Task\n\n"
        "In this section, you’ll see a SHAPE and hear a SOUND together.\n\n"
        "The same shape will be presented twice, each time with a different sound.\n"
        "Press ‘1’ with your LEFT index finger if the FIRST pair is correct.\n"
        "Press ‘0’ with your RIGHT index finger if the SECOND pair is correct.\n\n"
        "You’ll get FEEDBACK after each response.\n\n"
        "The correct pairings have been pre-assigned and are NOT based on the pairings you made previously.\n\n"
        "Please focus on learning the correct pairings.\n\n"
        "Try to respond as accurately and quickly as possible.\n\n"
        "Press SPACEBAR to begin.",
        ["space"]
    )
    # Experimenter skip: S on the instruction screen skips the first 60 trials (acquisition)
    skipped_phases = set()
    participant_data["crossmodal_skips"] = []
    if instruction_result == "s":
        skipped_phases.add("acquisition")
        participant_data["crossmodal_skips"].append({"phase": "acquisition", "skipped_at_trial": 1})
        print("Skipped acquisition phase (trials 1-60) from instruction screen.")

    try:
        print("Entering trial loop for Crossmodal with feedback...")
        all_tones = [pair[1] for pair in stimuli_pairs]

        def build_phase_trials(pairs, phase_label):
            """Build TRIALS_PER_PAIR_PER_PHASE trials per pair for one phase with exactly
            planned wrong sounds (see plan_incorrect_tones), half congruent-first and half
            congruent-second, then shuffle within the phase."""
            phase_trials = []
            for img_file, audio_file in pairs:
                available_tones = [snd for snd in all_tones if snd != audio_file]
                incorrect = plan_incorrect_tones(audio_file, available_tones, TRIALS_PER_PAIR_PER_PHASE)
                first, second = split_by_order(audio_file, incorrect)
                for wrong in first:    # correct sound plays first
                    phase_trials.append((img_file, audio_file, [audio_file, wrong], phase_label))
                for wrong in second:   # correct sound plays second
                    phase_trials.append((img_file, audio_file, [wrong, audio_file], phase_label))

                diffs = [crossWF_calc_trial_diff(audio_file, w) for w in incorrect]
                participant_data["crossmodal_difficulty_summary"].append({
                    "phase": phase_label,
                    "shape": img_file,
                    "correct_sound": audio_file,
                    "mean_difficulty": round(float(np.mean(diffs)), 3),
                    "mean_difficulty_correct_first": round(float(np.mean(
                        [crossWF_calc_trial_diff(audio_file, w) for w in first])), 3),
                    "mean_difficulty_correct_second": round(float(np.mean(
                        [crossWF_calc_trial_diff(audio_file, w) for w in second])), 3),
                    "wrong_sound_counts": ", ".join(
                        f"{t}x{incorrect.count(t)}" for t in available_tones),
                })
            random.shuffle(phase_trials)
            return phase_trials

        # Trials 1–60: original pairings; trials 61–120: reversed pairings.
        # Each phase is shuffled separately so the switch happens exactly at trial 61.
        acquisition_trials = build_phase_trials(stimuli_pairs, "acquisition")
        reversal_trials = build_phase_trials(reversal_pairs, "reversal")
        crossmodal_trials = acquisition_trials + reversal_trials

        print("\nDifficulty plan (same for every participant):")
        for row in participant_data["crossmodal_difficulty_summary"]:
            print(f"  {row['phase']:<11} {row['shape']}  correct={row['correct_sound']}  "
                  f"mean={row['mean_difficulty']:.1f}  wrong sounds: {row['wrong_sound_counts']}")
        assert len(crossmodal_trials) == TOTAL_CROSSMODAL_TRIALS, \
            f"Expected {TOTAL_CROSSMODAL_TRIALS} trials, got {len(crossmodal_trials)}"

        correct_feedback = visual.ImageStim(win, image="green_tick.png", size=(0.2, 0.2), pos=(0, 0))
        incorrect_feedback = visual.ImageStim(win, image="red_cross.png", size=(0.2, 0.2), pos=(0, 0))

        fixation = visual.TextStim(win, text="+", color="lightgrey", height=0.1, pos=(0, 0))
        prompt_sound2 = visual.TextStim(
            win,
            text="Press 1 (LEFT index) if FIRST pair is correct;\nPress 0 (RIGHT index) if SECOND pair is correct.",
            color="white", height=0.05, pos=(0, 0)
        )

        img_stim_left = visual.ImageStim(win, image=None, size=(0.3, 0.4), pos=(-0.5, 0))
        img_stim_right = visual.ImageStim(win, image=None, size=(0.3, 0.4), pos=(0.5, 0))

        # Make the progress bar
        cx, cy = 0, -0.6
        finalwidth = 1.4
        left = cx - (finalwidth / 2)
        progress_bar = visual.Rect(
            win,
            width=0, height=0.05,  # start at 0%
            pos=(cx, cy),
            lineColor="white", fillColor="white",
            autoDraw=False, name="progressbar"
        )

        # Stimulus parameters
        STIMULUS_DURATION = 1.0  # Keep it as 1.0s for crossmodal block

        # Generate non-negative Gaussian jitters centered at 500 ms
        interTrialPause = sample_non_negative_normal(mean_ITI, sd_ITI, len(crossmodal_trials))
        interStimulusPause = sample_non_negative_normal(mean_ISI, sd_ISI, len(crossmodal_trials))

        # Record distribute information
        participant_data["crossmodal_pause_durations"].append({
            "interStimulusPause_mean": float(np.mean(interStimulusPause)),
            "interStimulusPause_std": float(np.std(interStimulusPause, ddof=0)),
            "interStimulusPause_min": float(np.min(interStimulusPause)),
            "interStimulusPause_max": float(np.max(interStimulusPause)),

            "interTrialPause_mean": float(np.mean(interTrialPause)),
            "interTrialPause_std": float(np.std(interTrialPause, ddof=0)),
            "interTrialPause_min": float(np.min(interTrialPause)),
            "interTrialPause_max": float(np.max(interTrialPause)),
        })

        # --- Experimenter skip helpers (S key) ---
        # Pressing S during the first 60 trials jumps to trial 61 (reversal);
        # pressing S during trials 61-120 ends the crossmodal block.
        def skip_pressed():
            keys = event.getKeys(keyList=["escape", "s"])
            if "escape" in keys:
                win.close(); core.quit()
            return "s" in keys

        def wait_check_skip(duration):
            """Wait `duration` s; return True as soon as S is pressed."""
            timer = core.CountdownTimer(duration)
            while timer.getTime() > 0:
                if skip_pressed():
                    return True
                core.wait(0.002)
            return False

        def skip_phase(phase, trial_index):
            if phase not in skipped_phases:
                skipped_phases.add(phase)
                participant_data["crossmodal_skips"].append(
                    {"phase": phase, "skipped_at_trial": trial_index + 1})
                print(f"Skipped {phase} phase at trial {trial_index + 1}.")

        for trial_index, (img_file, audio_file, tones, phase) in enumerate(crossmodal_trials):
            if phase in skipped_phases:
                continue
            if skip_pressed():
                skip_phase(phase, trial_index)
                continue

            trial_clock = core.Clock()     # RT clock: reset at stimulus 1 onset
            image_path = os.path.join(image_dir, img_file)
            trial_difficulty = crossWF_calc_trial_diff(tones[0], tones[1])

            # Update progress bar
            progress = trial_index / float(len(crossmodal_trials) - 1)  # progress fraction (0–1)
            width = finalwidth * progress
            progress_bar.width = width
            progress_bar.pos = (left + width/2,cy)
            progress_bar.autoDraw = True
            win.flip()

            # 1) Inter-Trial jitter (0.5s mean)
            win.flip()
            if wait_check_skip(interTrialPause[trial_index]):
                skip_phase(phase, trial_index)
                continue

            # --- Response collection runs from stimulus 1 onset onward ---
            # Key presses are accepted at any point after stimulus 1 appears (no minimum RT),
            # and RT is timed from stimulus 1 onset. The trial always plays through to the
            # END of stimulus 2, so every participant sees/hears both pairs in full:
            #   - press before/during stimulus 2 -> recorded, sequence keeps playing,
            #     then feedback right after stimulus 2 (no prompt screen)
            #   - no press by the end of stimulus 2 -> prompt appears, 4 s to respond
            # Only the FIRST press counts; later presses in the same trial are ignored.
            response = None
            reaction_time = "NA"      # RT from stimulus 1 onset
            response_stage = "NA"     # when the press happened: stim1 / fixation / isi / stim2 / prompt

            def collect_during(duration, stage, stop_on_response, record):
                """Wait `duration` s while watching for keys.
                Returns ("s", None, stage) immediately on skip. Otherwise returns the first
                1/0 press as (key, rt, stage), or None. If stop_on_response is False, the full
                duration is still waited out after a press. If record is False, presses are ignored."""
                first_press = None
                timer = core.CountdownTimer(duration)
                while timer.getTime() > 0:
                    for key, t in event.getKeys(keyList=RESPONSE_KEYS + ["escape", "s"], timeStamped=trial_clock):
                        key = NUMPAD_TO_DIGIT.get(key, key)  # numpad 1/0 count the same as top-row 1/0
                        if key == "escape":
                            win.close(); core.quit()
                        if key == "s":
                            return ("s", None, stage)
                        if record and first_press is None:
                            first_press = (key, round(t, 3), stage)
                    if first_press is not None and stop_on_response:
                        return first_press
                    core.wait(0.002)
                return first_press

            def show_and_collect(draw_fn, duration, stage, sound_key=None, first=False,
                                 stop_on_response=False, record=True):
                draw_fn()
                if first:
                    # Start the RT clock and discard earlier presses on the exact frame stim 1 appears
                    win.callOnFlip(trial_clock.reset)
                    win.callOnFlip(event.clearEvents)
                win.flip()
                if sound_key is not None:
                    main_sounds[sound_key].stop()
                    main_sounds[sound_key].play()
                return collect_during(duration, stage, stop_on_response, record)

            img_stim_left.image = image_path
            img_stim_right.image = image_path
            fixation.pos = (0, 0)

            sequence = [
                # (draw function, duration, stage label, sound to play)
                (img_stim_left.draw, STIMULUS_DURATION, "stim1", tones[0]),            # shape + sound 1
                (fixation.draw, FIXATION_DURATION, "fixation", None),                  # fixation
                (lambda: None, interStimulusPause[trial_index], "isi", None),          # ISI jitter (blank)
                (img_stim_right.draw, STIMULUS_DURATION, "stim2", tones[1]),           # shape + sound 2
                (prompt_sound2.draw, 4.0, "prompt", None),                             # response window (4 s)
            ]

            result = None
            for step_i, (draw_fn, dur, stage, snd) in enumerate(sequence):
                if stage == "prompt" and result is not None:
                    break  # already answered during the stimuli -> straight to feedback
                step_result = show_and_collect(
                    draw_fn, dur, stage, sound_key=snd, first=(step_i == 0),
                    stop_on_response=(stage == "prompt"),  # only the prompt ends on a press
                    record=(result is None),                # only the first press counts
                )
                if step_result is not None and step_result[0] == "s":
                    result = step_result
                    break
                if result is None and step_result is not None:
                    result = step_result

            # Make sure no sound is still playing before feedback
            main_sounds[tones[0]].stop()
            main_sounds[tones[1]].stop()

            if result is not None and result[0] == "s":
                skip_phase(phase, trial_index)
                win.flip()
                continue
            if result is not None:
                response, reaction_time, response_stage = result
            else:
                response = "NA"  # timeout: no press within 4 s of the prompt

            correct_sound = audio_file  # correct sound for this trial's phase (acquisition or reversal)
            correct_answer = "1" if tones[0] == correct_sound else "0"

            participant_data["reaction time"].append(reaction_time)
            if response == correct_answer:
                participant_data["crossmodal with feedback correct"] += 1
                correct_feedback.draw()
            else:
                participant_data["crossmodal with feedback incorrect"] += 1
                incorrect_feedback.draw()
            win.flip()
            
            # FEEDBACK DURATION (0.5s); S here skips the rest of the phase after this trial is saved
            if wait_check_skip(0.5):
                skip_phase(phase, trial_index)

            # Record trial data
            participant_data["crossmodal_wf_log"].append({
                "trial_index": trial_index,
                "trial_number": trial_index + 1,
                "phase": phase,
                "trial_type": "shape+2sounds",
                "stimulus": img_file,
                "audio": audio_file,
                "tones_order": tones,
                "correct_answer": correct_answer,
                "response": response,
                "reaction_time": reaction_time,          # from stimulus 1 onset
                "response_stage": response_stage,        # stim1 / fixation / isi / stim2 / prompt
                "trial_difficulty": trial_difficulty,
                "interStimulusPause": float(interStimulusPause[trial_index]),
                "interTrialPause": float(interTrialPause[trial_index])
            })

        progress_bar.autoDraw = False
        end_msg = visual.TextStim(
            win,
            text="You have completed this section.\n\nPress SPACEBAR to continue.",
            color="lightgrey", height=0.06, pos=(0, 0)
        )
        end_msg.draw()
        win.flip()
        event.waitKeys(keyList=["space"])

        print("Crossmodal with feedback completed successfully.")
        return "done"

    except Exception as e:
        print("Error during crossmodal with feedback:")
        traceback.print_exc()
        core.quit()


# === Always collect participant ID and set up paths before anything else ===
participant_id = get_participant_id()
participant_data = {
    "participant_id": participant_id,
    "task order": "",
    "crossmodal with feedback correct": 0,
    "crossmodal with feedback incorrect": 0,
    "reaction time": [],
    "crossmodal_wf_log": [],
    "free_pairings": [],
}

# Set image/audio directories (adjust as needed for your experiment)
image_dir = os.path.join(SCRIPT_DIR, "generated_shapes")
audio_dir = os.path.join(SCRIPT_DIR, "generated_sounds")

# Check that all needed files exist before opening the fullscreen window,
# so a missing file gives a readable error instead of a crash mid-experiment.
required_files = (
    [os.path.join(image_dir, s) for s, _ in stimuli_pairs]
    + [os.path.join(audio_dir, a) for _, a in stimuli_pairs]
    + [os.path.join(SCRIPT_DIR, f) for f in ("musical_note.png", "green_tick.png", "red_cross.png")]
)
missing = [f for f in required_files if not os.path.isfile(f)]
if missing:
    print("Missing stimulus files:\n  " + "\n  ".join(missing))
    core.quit()

# === Create PsychoPy window early so it's available for all functions ===
# useRetina=True keeps "norm" units and image sizes correct on Retina displays.
try:
    win = visual.Window(fullscr=True, color="gray", units="norm", allowGUI=True,
                        useRetina=True)
except Exception as e:
    print(f"Error creating window: {str(e)}")
    core.quit()

# On Windows the fullscreen window can open behind the console/dialog and miss
# key presses until clicked; bring it to the front and give it keyboard focus.
try:
    win.winHandle.activate()
except Exception:
    pass


# === Preload audio ===
main_sounds = preload_sounds(audio_dir)

# === Experiment flow ===

# Free Pairing — Block 1 (welcome text)
intro_text_block1 = (
    "Welcome to the experiment!\n\n"
    "On the next screen, you’ll see a list of shapes and a list of sounds.\n"
    "Click a musical note to hear its sound,\n"
    "then click the shape you think goes best with that sound.\n\n"
    "Press SPACEBAR to continue."
)
result = free_pairings_block(intro_text_block1, "First")
if result == "skip":
    print("Free pairings block 1 skipped.")
save_free_pairings_to_excel("free_pairings_block1.xlsx")

# Crossmodal with Feedback (keys: 1 = FIRST, 0 = SECOND; use left/right index fingers)
result = crossmodal_with_feedback()
if result == "skip":
    print("Crossmodal with feedback skipped.")
save_crossmodal_with_feedback_to_excel()

# Free Pairing — Block 2 (non-redundant intro text)
intro_text_block2 = (
    "In this section, you will try to remember the pairings you learned earlier.\n\n"
    "Click a musical note to hear its sound,\n"
    "then click the shape you think is correctly paired with that sound based on what you have learned.\n\n"
    "Press SPACEBAR to continue."
)
result = free_pairings_block(intro_text_block2, "Second")
if result == "skip":
    print("Free pairings block 2 skipped.")
save_free_pairings_to_excel("free_pairings_block2.xlsx")

# End Survey
run_end_survey_adv()

# Save again (redundant but safe)
save_crossmodal_with_feedback_to_excel()

# Cleanup
win.close()
core.quit()