# GLaDOS Voice Pack for Dreame X40 Ultra

A custom voice pack for the **Dreame X40 Ultra** robot vacuum that replaces all 514 voice prompts with GLaDOS-style lines from Portal. Every notification, error message, and status update has been rewritten in GLaDOS's sardonic, passive-aggressive personality and synthesized using a GLaDOS TTS voice.

> *"Cleaning task completed. You're welcome for doing your job."*

## Features

- **514 custom .ogg voice files** — drop-in replacement for the stock Dreame voice pack
- **GLaDOS personality** — sardonic, condescending, passive-aggressive, with subtle Portal references
- **Core meaning preserved** — you can still understand every notification (cleaning started, error messages, battery level, etc.)
- **Full documentation** — Excel spreadsheets mapping every sound ID to its original and GLaDOS text
- **OGG mono 16kHz** — exact format the Dreame firmware expects
- **Sound effects preserved** — startup chime, shutdown sound, animal/pet interaction sounds copied from original

## Quick Install via Valetudo

1. Package the voice files:
   ```bash
   cd voice_pack
   tar -czf ../glados_voice_pack.tar.gz *.ogg
   ```

2. Host the tar.gz file somewhere accessible (local HTTP server, file share, etc.):
   ```bash
   # Example: simple Python HTTP server
   cd ..
   python -m http.server 8000
   ```

3. In **Valetudo** web UI, go to:
   - **Robot Settings** > **Misc Settings** > **Voice packs**
   - Enter the URL to your `glados_voice_pack.tar.gz`
   - Provide the language code: `T2`
   - Calculate and enter the MD5 hash:
     ```bash
     md5sum glados_voice_pack.tar.gz
     ```

4. The robot will download and install the voice pack.

### Alternative: Manual SCP Install

If the Valetudo method doesn't work, you can copy files directly via SSH:

```bash
scp voice_pack/*.ogg root@<robot-ip>:/data/personalized_voice/CUSTOM/
```

Then reboot the robot or switch the voice in the Dreame app.

## What's Included

```
voice_pack/          514 GLaDOS .ogg voice files (0.ogg - 694.ogg)
docs/
  transcriptions.csv                       Raw Whisper transcriptions of original sounds
  Dreame_X40_Ultra_Complete_Sounds.xlsx    Full sound list with categories & transcriptions
  Dreame_X40_Ultra_GLaDOS_Voice_Pack.xlsx  Side-by-side original vs GLaDOS text
scripts/
  glados_voice_pack.py      Main generator script (rewrites + Kokoro TTS + ffmpeg)
  transcribe_sounds.py      Whisper transcription script for original .ogg files
  create_full_excel.py      Excel generator for the complete sound documentation
```

## Sample Lines

| ID | Original | GLaDOS |
|----|----------|--------|
| 7 | Start cleaning. | Commencing cleaning. Try to stay out of my way. |
| 12 | Cleaning task completed. | Cleaning complete. Your floors are now slightly less disgusting. |
| 40 | Robot stuck. Please move it to a new position to restart. | I'm trapped. Move me somewhere less pathetic. |
| 84 | Mapping completed. | Mapping complete. I now know your home better than you do. |
| 162 | Camera is on. | Camera activated. I can see you now. Smile. |
| 331 | No error found. | No errors found. The device is functioning perfectly. Unlike most things in your life. |
| 493 | Ok, start to clean the bedroom. | Cleaning the bedroom. Open the door. I promise not to judge your decor. |
| 515 | Excuse me, could you lift your feet? | Excuse me. Could you lift your feet so I can clean this area? Please. |

## How It Was Made

1. **Extracted** the official Dreame X40 Ultra voice pack (Chinese standard Mandarin package from Dreame's CDN)
2. **Transcribed** all 514 .ogg files using OpenAI Whisper (base model)
3. **Rewrote** every voice prompt in GLaDOS's personality while preserving the core meaning
4. **Synthesized** audio using [Kokoro TTS](https://github.com/dnhkng/GLaDOS) with the GLaDOS voice model
5. **Converted** all output to OGG Vorbis (mono, 16kHz) using ffmpeg

## Regenerating the Voice Pack

If you want to modify lines or regenerate the audio:

### Prerequisites

- Python 3.9+
- ffmpeg
- A running Kokoro TTS server (from the [GLaDOS project](https://github.com/dnhkng/GLaDOS))

### Steps

1. Start the Kokoro TTS server:
   ```bash
   # From the GLaDOS repo
   docker compose up -d --build
   # Or: python scripts/install.py --api && ./scripts/serve
   ```

2. Edit the `GLADOS_REWRITES` dictionary in `scripts/glados_voice_pack.py` with your custom lines.

3. Run the generator:
   ```bash
   pip install requests openpyxl
   python scripts/glados_voice_pack.py
   ```

   This generates both the Excel documentation and all .ogg files.

## Sound ID Reference

The voice pack covers these categories:

| Category | ID Range | Count | Description |
|----------|----------|-------|-------------|
| Core System | 0-31 | ~25 | Startup, shutdown, network, updates |
| Cleaning | 7-12, 56-62, 126-148 | ~40 | Start/stop/resume various cleaning modes |
| Errors | 34-53, 71-81, 438-460 | ~50 | Sensor errors, stuck, entangled, blocked |
| Base Station | 91-118 | ~25 | Water tanks, dust bag, mop washing, child lock |
| Voice Responses | 190-294 | ~90 | OK confirmations, mode changes, suction/humidity |
| Extended Errors | 296-401 | ~60 | Network diagnostics, self-test, activation |
| Room Commands | 492-507 | 16 | Room-specific cleaning (living room, bedroom, etc.) |
| Battery Levels | 526-626 | 101 | Individual announcements for 0%-100% |
| Voice Tutorials | 641-694 | ~15 | Voice assistant usage instructions |
| Sound Effects | 0, 200, 274, 684-688 | 10 | Chimes, notification ding, animal/pet sounds |

## Compatibility

- **Dreame X40 Ultra** (dreame.vacuum.r2416c) — primary target
- Should work on other recent Dreame vacuums that use the same voice pack format (L10S Ultra, X50 Ultra, etc.)
- Requires **Valetudo** or **root access** for installation

## Credits

- **GLaDOS character** by Valve (Portal series)
- **GLaDOS TTS voice** via [Kokoro / GLaDOS project](https://github.com/dnhkng/GLaDOS) by dnhkng
- **Sound list** sourced from community voice pack projects:
  - [ccoors/dreame_voice_packs](https://github.com/ccoors/dreame_voice_packs)
  - [Findus23/voice_pack_dreame](https://github.com/Findus23/voice_pack_dreame)
  - [Makers-Im-Zigerschlitz/voicepacks_dreame](https://github.com/Makers-Im-Zigerschlitz/voicepacks_dreame)
- **Transcription** via [OpenAI Whisper](https://github.com/openai/whisper)

## Disclaimer

This project is a fan creation for personal use. GLaDOS and Portal are trademarks of Valve Corporation. This project is not affiliated with, endorsed by, or associated with Valve Corporation or Dreame Technology. The voice pack is provided as-is for entertainment purposes.

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.

Note: The GLaDOS character and Portal franchise are property of Valve Corporation. The generated voice audio uses the Kokoro TTS engine. This license applies to the scripts, documentation, and project structure only.
