"""公共配置与路径。"""
import json
import os
import sys

TOOLS_DIR = os.path.dirname(os.path.abspath(__file__))

with open(os.path.join(TOOLS_DIR, "config.json"), encoding="utf-8") as f:
    CONFIG = json.load(f)

BANK_DIR = os.path.normpath(os.path.join(TOOLS_DIR, CONFIG["bank_dir"]))
INDEX_PATH = os.path.join(BANK_DIR, CONFIG["index_file"])
QUESTIONS_DIR = os.path.join(BANK_DIR, "questions")
STAGING_DIR = os.path.join(BANK_DIR, "staging")
OUTPUT_DIR = os.path.join(BANK_DIR, "output")
KNOWLEDGE_DIR = os.path.join(TOOLS_DIR, "knowledge")


def utf8_stdout():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass


def load_knowledge(grade_term):
    """读取 knowledge/<年级学期>.json，不存在时返回 None。"""
    path = os.path.join(KNOWLEDGE_DIR, f"{grade_term}.json")
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def bank_rel(path):
    """转成相对题库目录的路径（存进索引表）。"""
    return os.path.relpath(path, BANK_DIR).replace("\\", "/")


def bank_abs(rel):
    return os.path.normpath(os.path.join(BANK_DIR, rel))
