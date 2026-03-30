import whisper
import os
import json
import csv

SOUND_DIR = r"D:\claude code\glados\X40 Soundpack"
OUTPUT_CSV = r"D:\claude code\glados\transcriptions.csv"

# Add ffmpeg to PATH
os.environ["PATH"] = r"C:\Users\Sebas-Workstation\AppData\Local\Microsoft\WinGet\Links" + os.pathsep + os.environ["PATH"]

# Get all ogg files sorted numerically
ogg_files = [f for f in os.listdir(SOUND_DIR) if f.endswith('.ogg')]
ogg_files.sort(key=lambda x: int(x.replace('.ogg', '')))

print(f"Found {len(ogg_files)} .ogg files to transcribe")
print("Loading Whisper model (base)...")

model = whisper.load_model("base")

results = []
for i, fname in enumerate(ogg_files):
    fpath = os.path.join(SOUND_DIR, fname)
    fid = int(fname.replace('.ogg', ''))

    try:
        result = model.transcribe(fpath, language="en", fp16=False)
        text = result["text"].strip()

        # Check if it detected speech or not
        no_speech_prob = 0
        if result.get("segments"):
            no_speech_prob = max(s.get("no_speech_prob", 0) for s in result["segments"])

        # Get duration
        duration = 0
        if result.get("segments"):
            duration = max(s.get("end", 0) for s in result["segments"])

        results.append({
            "id": fid,
            "filename": fname,
            "transcription": text,
            "no_speech_prob": round(no_speech_prob, 3),
            "duration": round(duration, 1)
        })

        if (i + 1) % 25 == 0 or i == 0:
            print(f"  [{i+1}/{len(ogg_files)}] {fname}: {text[:80]}...")

    except Exception as e:
        results.append({
            "id": fid,
            "filename": fname,
            "transcription": f"[ERROR: {str(e)}]",
            "no_speech_prob": 1.0,
            "duration": 0
        })
        print(f"  [{i+1}/{len(ogg_files)}] {fname}: ERROR - {e}")

# Save to CSV
with open(OUTPUT_CSV, 'w', newline='', encoding='utf-8') as f:
    writer = csv.DictWriter(f, fieldnames=["id", "filename", "transcription", "no_speech_prob", "duration"])
    writer.writeheader()
    writer.writerows(results)

print(f"\nDone! Saved {len(results)} transcriptions to {OUTPUT_CSV}")

# Print some stats
speech_files = [r for r in results if r["no_speech_prob"] < 0.5]
non_speech_files = [r for r in results if r["no_speech_prob"] >= 0.5]
print(f"Speech detected: {len(speech_files)} files")
print(f"Non-speech (sounds/effects): {len(non_speech_files)} files")

# Print non-speech files (likely animal sounds, chimes, etc.)
if non_speech_files:
    print("\nNon-speech files (likely sound effects, animal sounds, chimes):")
    for r in non_speech_files:
        print(f"  {r['filename']}: {r['transcription']} (no_speech_prob={r['no_speech_prob']})")
