import os
from pathlib import Path

def save_file(data, filename: str):
    """
    Save binary or text data to a file.
    """
    mode = "wb" if isinstance(data, (bytes, bytearray)) else "w"
    with open(filename, mode) as f:
        f.write(data)
    return filename

# Optionally, keep the original save_temp_file for compatibility

def save_temp_file(uploaded_file, out_dir: Path) -> str:
    out_path = out_dir / uploaded_file.name
    with open(out_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return str(out_path)
