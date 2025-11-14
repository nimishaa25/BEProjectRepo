import os
import uuid
import requests
from flask import Flask, request, jsonify, send_file, render_template
from docx import Document
from ppt_generation import create_ppt_from_notes
from datetime import datetime
import pyttsx3  # ✅ Offline text-to-speech

# ------------------------------
# Flask App Configuration
# ------------------------------
app = Flask(__name__, template_folder="templates")

OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ------------------------------
# OpenRouter Setup
# ------------------------------
OPENROUTER_API = "https://openrouter.ai/api/v1/chat/completions"
API_KEY = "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"
MODEL = "mistralai/mistral-7b-instruct:free"

# ------------------------------
# Generate Notes Function
# ------------------------------
'''def generate_notes(topic, unit="General"):
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }

    current_date = datetime.now().strftime("%d-%m-%Y")

    prompt = f"""
You are a study notes generator.
Always output in plain text only (no Markdown, no *, no #, no symbols).
Follow the exact structure below.

Topic: {topic}
Unit/Module: {unit}
Date: {current_date}

1. Overview
(2–3 sentences explaining the importance of the topic)

2. Introduction
(Detailed introduction and background context)

3. Prerequisites
(List required prior knowledge with short explanations)

4. Principles
(Core scientific principles, laws, or rules)

5. Detailed Breakdown
(Explain subtopics in detail, processes, mechanisms, classifications)

6. Formulas
(List important equations, define each variable, explain derivations and limitations)

7. Terminology
(Glossary of key terms with definitions)

8. Examples
(Provide simple to advanced worked-out examples and real-world applications)

9. Visual Descriptions
(Describe diagrams, charts, or graphs that would help students visualize the topic)

10. Historical Context
(Mention key figures, discoveries, and experiments in history)

11. Summary
(Bullet-point summary of the most important takeaways)

12. Self-Assessment
(Create at least 5 recall, application, and analytical questions)

13. Further Resources
(List textbooks, research papers, videos, or online resources for further reading)

Please follow all 13 numbered sections exactly as listed above.
"""

    payload = {
        "model": MODEL,
        "messages": [
            {"role": "system", "content": "You are an AI that generates structured, textbook-style study notes for students."},
            {"role": "user", "content": prompt}
        ],
        "max_tokens": 4000,
        "temperature": 0.7,
        "top_p": 0.9
    }

    response = requests.post(OPENROUTER_API, headers=headers, json=payload)
    print("STATUS:", response.status_code)
    print("RESPONSE:", response.text[:500])

    if response.status_code != 200:
        return None, f"Error: {response.text}"

    data = response.json()
    choices = data.get("choices", [])
    notes = ""

    if choices and "message" in choices[0] and "content" in choices[0]["message"]:
        notes = choices[0]["message"]["content"].strip()

    if not notes:
        notes = f" Model returned no content. Try again or switch to another model.\n\n(Raw API response: {data})"
        print(" Warning: Empty content received from model.")

    notes = notes.replace("*", "").replace("#", "").replace("**", "").replace("```", "")

    # Save DOCX
    docx_filename = f"{topic}_{uuid.uuid4().hex[:8]}.docx"
    docx_path = os.path.join(OUTPUT_DIR, docx_filename)

    doc = Document()
    doc.add_heading(f"Topic: {topic}", level=1)
    doc.add_paragraph(f"Unit/Module: {unit}")
    doc.add_paragraph(f"Date: {current_date}")
    doc.add_paragraph("")
    doc.add_paragraph(notes)
    doc.save(docx_path)

    return notes, docx_filename'''

def generate_notes(topic, unit="General"):
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }

    current_date = datetime.now().strftime("%d-%m-%Y")

    prompt = f"""
You are a study notes generator.
Always output in plain text only (no Markdown, no *, no #, no symbols).
Follow the exact structure below.

Topic: {topic}
Unit/Module: {unit}
Date: {current_date}

1. Overview
(2–3 sentences explaining the importance of the topic)

2. Introduction
(Detailed introduction and background context)

3. Prerequisites
(List required prior knowledge with short explanations)

4. Principles
(Core scientific principles, laws, or rules)

5. Detailed Breakdown
(Explain subtopics in detail, processes, mechanisms, classifications)

6. Formulas
(List important equations, define each variable, explain derivations and limitations)

7. Terminology
(Glossary of key terms with definitions)

8. Examples
(Provide simple to advanced worked-out examples and real-world applications)

9. Visual Descriptions
(Describe diagrams, charts, or graphs that would help students visualize the topic)

10. Historical Context
(Mention key figures, discoveries, and experiments in history)

11. Summary
(Bullet-point summary of the most important takeaways)

12. Self-Assessment
(Create at least 5 recall, application, and analytical questions)

13. Further Resources
(List textbooks, research papers, videos, or online resources for further reading)

Please follow all 13 numbered sections exactly as listed above.
"""

    payload = {
        "model": MODEL,
        "messages": [
            {
                "role": "system",
                "content": "You are an AI that generates structured, textbook-style study notes for students."
            },
            {"role": "user", "content": prompt}
        ],
        "max_tokens": 4000,
        "temperature": 0.7,
        "top_p": 0.9
    }

    response = requests.post(OPENROUTER_API, headers=headers, json=payload)
    print("STATUS:", response.status_code)

    if response.status_code != 200:
        print("❌ API returned error:", response.text)
        return None, f"Error: {response.text}"

    try:
        data = response.json()
        choices = data.get("choices", [])
        if not choices:
            raise ValueError("No 'choices' field in API response.")

        notes = choices[0]["message"]["content"].strip()
        if not notes:
            raise ValueError("Empty content received from model.")
    except Exception as e:
        print(f"⚠️ Model returned no valid content: {e}")
        print("Raw response:", response.text[:500])
        return None, f"Model returned no content. Try again or switch model.\n\n(Raw: {response.text[:500]})"

    # Clean formatting
    notes = notes.replace("*", "").replace("#", "").replace("**", "").replace("```", "")

    # Save DOCX
    docx_filename = f"{topic}_{uuid.uuid4().hex[:8]}.docx"
    docx_path = os.path.join(OUTPUT_DIR, docx_filename)

    doc = Document()
    doc.add_heading(f"Topic: {topic}", level=1)
    doc.add_paragraph(f"Unit/Module: {unit}")
    doc.add_paragraph(f"Date: {current_date}")
    doc.add_paragraph("")
    doc.add_paragraph(notes)
    doc.save(docx_path)

    return notes, docx_filename


# ------------------------------
# Generate Audio (Offline using pyttsx3)
# ------------------------------
def generate_audio(notes_text, topic):
    if not notes_text.strip():
        print("⚠️ Skipping audio generation — empty text.")
        return None

    try:
        engine = pyttsx3.init()
        # Optional: adjust voice rate or volume
        engine.setProperty('rate', 170)
        engine.setProperty('volume', 1.0)

        audio_filename = f"{topic}_{uuid.uuid4().hex[:8]}.mp3"
        audio_path = os.path.join(OUTPUT_DIR, audio_filename)

        #print("🎧 Generating offline audio...")
        engine.save_to_file(notes_text[:5000], audio_path)
        engine.runAndWait()
        #print(f"✅ Audio saved at: {audio_path}")

        return audio_filename
    except Exception as e:
        print("Audio generation failed:", e)
        return None

# ------------------------------
# Routes
# ------------------------------
@app.route("/")
def home():
    return render_template("index.html")

@app.route("/generate", methods=["POST"])
def generate():
    data = request.json
    topic = data.get("topic", "").strip()
    unit = data.get("unit", "General")

    if not topic:
        return jsonify({"error": "No topic provided."}), 400

    notes, docx_filename = generate_notes(topic, unit)
    if notes is None:
        return jsonify({"notes": docx_filename}), 500

    ppt_path = create_ppt_from_notes(
        notes_text=notes,
        topic=topic,
        unit=unit,
        metadata={}
    )

    ppt_filename = os.path.basename(ppt_path)
    audio_filename = generate_audio(notes, topic)

    return jsonify({
        "notes": notes,
        "docx_file": f"/download/{docx_filename}" if docx_filename else None,
        "pptx_file": f"/download/{ppt_filename}" if ppt_filename else None,
        "audio_file": f"/download/{audio_filename}" if audio_filename else None
    })

@app.route("/download/<path:filename>")
def download(filename):
    filepath = os.path.join(OUTPUT_DIR, filename)
    if not os.path.exists(filepath):
        return "File not found", 404
    return send_file(filepath, as_attachment=True)

# ------------------------------
# Run App
# ------------------------------
if __name__ == "__main__":
    app.run(debug=True)
