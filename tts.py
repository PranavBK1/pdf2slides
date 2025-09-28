import pyttsx3
from gtts import gTTS

def text_to_speech(text: str, out_path: str, engine: str = "gtts"):
    """
    Generate speech from text. Options: 'gtts' (Google TTS), 'pyttsx3' (offline).
    """
    if engine == "pyttsx3":
        tts_engine = pyttsx3.init()
        tts_engine.save_to_file(text, out_path)
        tts_engine.runAndWait()
    else:  # default gTTS
        tts = gTTS(text)
        tts.save(out_path)


# --- Added for streamlit_app.py compatibility ---
def texts_to_audio_files(texts, out_dir, method="gtts", lang="en"):
    """
    Generate audio files for a list of texts. Returns list of file paths.
    """
    import os
    os.makedirs(out_dir, exist_ok=True)
    audio_paths = []
    for idx, text in enumerate(texts):
        out_path = os.path.join(out_dir, f"slide_{idx+1}.mp3")
        text_to_speech(text, out_path, engine=method)
        audio_paths.append(out_path)
    return audio_paths
