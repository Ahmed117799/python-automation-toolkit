# -*- coding: utf-8 -*-
"""
Created on Tue Apr 14 01:07:32 2026

@author: dell
"""

import json
from googletrans import Translator

# List of target languages with ISO codes
languages = {
    "ar": "Arabic",
    "es": "Spanish",
    "fr": "French",
    "tr": "Turkish",
    "zh-cn": "Chinese",
    "hi": "Hindi",
    "de": "German",
    "pt-pt": "Portuguese (Portugal)",
    "pt": "Portuguese (Brazil)",
    "ru": "Russian",
    "it": "Italian",
    "ja": "Japanese",
    "id": "Indonesian",
    "ko": "Korean",
    "fi": "Finnish",
    "da": "Danish",
    "no": "Norwegian",
    "sv": "Swedish"
}

# Load English JSON file
with open("en.json", "r", encoding="utf-8") as f:
    data = json.load(f)

translator = Translator()

# Translate values and save per language
for code, lang_name in languages.items():
    translated_data = {}
    for key, value in data.items():
        if isinstance(value, str) and value.strip():
            translated_text = translator.translate(value, src="en", dest=code).text
            translated_data[key] = translated_text
        else:
            translated_data[key] = value  # keep empty or non-string values

    # Save to new JSON file
    filename = f"{code}.json"
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(translated_data, f, ensure_ascii=False, indent=4)

    print(f"Saved {filename} ({lang_name})")
