# web.py
from pathlib import Path
import parser

def run(data):
    Path("upload.xlsx").write_bytes(bytes(data.to_py()))
    return parser.parseFromWeb("upload.xlsx", Path(__file__).resolve().parent.parent)

def skippedClasses():
    return parser.skippedClass()