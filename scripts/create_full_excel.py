import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Read transcriptions
transcriptions = {}
with open(r"D:\claude code\glados\transcriptions.csv", 'r', encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        transcriptions[int(row['id'])] = row

# Known community descriptions (for comparison)
community_known = {
    0: "Startup sound", 1: "Waiting for the network configuration.",
    2: "Unable to connect to the wifi network. Please check wifi password and try again later.",
    3: "Unable to connect to the server. Please check your local network and try again later.",
    4: "Robot has exited network configuration mode.", 5: "Network connected successfully.",
    6: "Network connection failed. Please try again later.", 7: "Start cleaning.",
    8: "Start spot cleaning.", 9: "Start scheduled cleaning.", 10: "Start resuming cleaning.",
    11: "Paused.", 12: "Cleaning task completed.", 13: "Returning to the dock to charge.",
    14: "Low battery. Returning to the dock to charge. Robot will resume working after charging.",
    17: "Please move robot to the dock to charge.", 18: "Charging.",
    19: "Please move robot from the dock before turning it off.", 20: "Low battery.",
    21: "Low battery. Robot will turn off.",
    25: "Low battery. Unable to carry out the scheduled cleanup.",
    26: "Restoring to factory settings.",
    27: "Updating. Taking about five minutes. Do not turn off nor start a cleaning task.",
    28: "Updated successfully.", 29: "Update failed, please try again.",
    30: "Positioning, please wait.",
    31: "Positioning failed. Map is invalid. Robot will start a new cleanup.",
    34: "Dustbin not installed. Please install it.",
    35: "Main brush error. Please check and clean it.",
    36: "Side brush error. Please check and clean it.",
    37: "Right wheel error. Please check and clean it.",
    38: "Left wheel error. Please check and clean it.",
    39: "Please clean cliff sensor.",
    40: "Robot stuck. Please move it to a new position to restart.",
    41: "Robot's wheels suspended. Please move robot back on the ground.",
    42: "Please check and clean filter.",
    43: "Bumper error. Please gently tap to see if it rebounds.",
    44: "Error. Please check the user manual or contact customer service.",
    45: "I am here.",
    46: "Robot and phone connected. Please return to App to wait for the result.",
    47: "Start charging.", 48: "Low battery. Returning to the dock.",
    50: "Charging error. Please clean charging contacts.",
    52: "Robot tilted. Please put it on a level ground to restart.",
    54: "Positioning succeeded. Resuming cleaning.",
    55: "Positioning succeeded. Resuming returning to the dock.",
    56: "Start selected room cleaning.", 57: "Start zoned cleaning.",
    58: "Proceed with cleaning task.",
    59: "Mopping completed. Please remove water tank timely.",
    61: "Start mopping.", 62: "Start remote control cleaning.",
    64: "Positioning failed. Map is invalid. Robot will return to dock.",
    65: "Resume returning to the dock.",
    66: "Filter worn out. Please replace it timely.",
    67: "Side brush worn out. Please replace it timely.",
    68: "Main brush worn out. Please replace it timely.",
    71: "Laser sensor error. Please check and clean the laser sensor.",
    72: "Please check whether laser distance sensor cover is jammed.",
    73: "Edge sensor error. Please check and clean it.",
    75: "Filter may not be dry or may be blocked.",
    77: "Please start robot in non-carpet area.",
    81: "Ultrasonic sensor error. Please restart robot or contact customer service.",
    82: "Start mapping.", 83: "Proceed with mapping.", 84: "Mapping completed.",
    85: "Positioning succeeded. Proceeding with mapping.",
    86: "Positioning failed. Restarting mapping.", 87: "Low battery. Returning to the dock.",
    91: "The clean water tank is not installed.",
    93: "There is not enough water in the clean water tank.",
    97: "The dust collection bag is not installed.",
    102: "The dust collection bag is full or the air duct is blocked.",
    105: "Start cleaning.", 106: "Start cleaning the mop.", 107: "Start dehydrating the mop.",
    108: "The water level of mop pad wash board is abnormal.",
    109: "An exception occurred in the dirty water tank.",
    110: "Start auto empty.", 111: "Mop pads off. Please install them before resuming working.",
    112: "Place robot back onto the self-wash base before use.",
    113: "Task completed. Please empty waste tank timely.",
    114: "Mop pads installed.", 115: "Mop pads removed.",
    116: "Child lock on. Buttons locked.", 117: "Child lock off. Buttons unlocked.",
    118: "Buttons locked. Press and hold the dock button to unlock.",
    126: "Start cleaning.", 127: "Start spot cleaning.", 128: "Start spot mopping.",
    129: "Start scheduled cleaning.", 130: "Start scheduled mopping.",
    133: "Start selected room cleaning.", 134: "Start selected room mopping.",
    135: "Start zoned cleaning.", 136: "Start zoned mopping.",
    137: "Resume cleaning.", 138: "Resume mopping.",
    139: "Resume returning to the base for self-cleaning.",
    140: "New environment is detected. Returning to the self-wash base.",
    142: "Mop pad worn out. Please replace it timely.",
    143: "Cleaning completed.", 144: "Mopping completed.",
    145: "Positioning successful. Resume cleaning.",
    146: "Positioning successful. Resume mopping.",
    148: "Return to the base for self-cleaning.",
    149: "Unable to reach the specified area. Please try to clear obstacles in the path.",
    150: "Unable to reach the specified area. Please try to delete no-go zones in the path.",
    151: "The path is blocked. Please try to clear obstacles around your robot.",
    152: "The path is blocked. Please try to delete no-go zones or move your robot out of this area.",
    153: "Your robot is detected in the no-go zone. Please move your robot out of this area.",
    156: "Mop pad tray uninstalled.",
    162: "Camera is on.", 163: "Camera monitoring.", 164: "Task ends.",
    166: "Please clean the foreign objects tangled in the mop pad.",
    169: "Mop pad drying complete.",
    171: "AI recognition function on.", 172: "AI recognition function off.",
    173: "Please replace the Silver Ion sterilizer.", 177: "Leaving the base station.",
    179: "Mop pad cleaned. The water in the clean water tank is insufficient.",
    181: "Insufficient water. Please fill the clean water tank.",
    186: "Please check the fresh tank.", 187: "It will take about 5 to 10 minutes.",
    188: "Automatic docking engaged.", 200: "Shutdown sound.",
    244: "Detergent bottle installed.", 257: "Camera monitoring exited.",
    258: "Self-positioned. Cruising started.",
    259: "Self-positioned. Proceeding to the designated location.",
    260: "Self-positioned. Cruising resumed.",
    261: "Self-positioned. Resume proceeding to the designated location.",
    262: "Self-positioning failed.", 266: "Please replace the detergent.",
    267: "Please clean the sensors.", 274: "*Ding sound*",
    280: "Start custom cleaning.",
    281: "The robot is auto emptying. Please try again later.",
    282: "The robot is cleaning the mop pad. Please try again later.",
    283: "The robot is not in the base station. Please try again later.",
    293: "Calling enabled.", 294: "Calling disabled.",
}

def categorize(sid, text):
    t = text.lower()
    if 526 <= sid <= 626:
        return "Battery Level"
    if 492 <= sid <= 507:
        return "Voice Command - Room Cleaning"
    if sid in (641, 642, 643, 644, 645, 646, 647, 648, 659, 694):
        return "Voice Assistant Tutorial"
    if sid in (684, 685, 686, 687, 688):
        return "Sound Effect / Animal Sound"
    if sid in (0, 200, 274, 436, 488):
        return "Sound Effect"
    if 'battery' in t or 'low battery' in t or 'charg' in t:
        return "Battery & Charging"
    if 'network' in t or 'wifi' in t or 'wi-fi' in t or 'server' in t or 'connect' in t:
        return "Network & Setup"
    if 'map' in t and ('start' in t or 'proceed' in t or 'complet' in t or 'position' in t or 'restart' in t):
        return "Mapping"
    if 'position' in t:
        return "Navigation"
    if 'sensor' in t or 'error' in t or 'stuck' in t or 'block' in t or 'unable' in t or 'fail' in t or 'entangle' in t or 'suspend' in t or 'tilt' in t or 'no-go' in t or 'no go' in t or 'trap' in t:
        return "Error & Troubleshooting"
    if 'mop' in t or 'washboard' in t or 'wash board' in t or 'dehydrat' in t or 'dry' in t:
        return "Mop & Washing"
    if 'water tank' in t or 'water level' in t or 'water supply' in t or 'drain' in t:
        return "Water System"
    if 'dust' in t or 'empty' in t or 'auto empty' in t:
        return "Dust Collection"
    if 'camera' in t or 'video' in t or 'cruising' in t or 'calling' in t or 'monitor' in t:
        return "Camera & Video"
    if 'pet' in t or 'finding pet' in t:
        return "Pet Features"
    if 'child lock' in t or 'button' in t or 'lock' in t:
        return "Child Lock"
    if 'filter' in t or 'worn' in t or 'replace' in t or 'steriliz' in t or 'detergent' in t or 'scale inhibitor' in t:
        return "Maintenance"
    if 'clean' in t or 'vacu' in t or 'sweep' in t or 'spot' in t or 'zone' in t or 'room' in t or 'mop' in t or 'custom' in t or 'stain' in t:
        return "Cleaning"
    if 'suction' in t or 'humid' in t or 'volume' in t or 'mode' in t or 'quiet' in t or 'standard' in t or 'strong' in t or 'turbo' in t:
        return "Settings & Modes"
    if 'updat' in t or 'factory' in t or 'language' in t or 'activat' in t or 'welcome' in t:
        return "System"
    if 'okay' in t or 'ok' in t or 'sorry' in t or 'found' in t or 'coming' in t or 'heading' in t or 'leaving' in t or 'return' in t:
        return "Voice Response"
    if 'today' in t or 'day' in t:
        return "Date & Time"
    return "Other"

# Build workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "X40 Ultra Complete Sound List"

# Styles
h_font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
h_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
new_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
effect_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
normal_font = Font(name="Calibri", size=10)
bold_font = Font(name="Calibri", size=10, bold=True)
wrap = Alignment(wrap_text=True, vertical="center")
center = Alignment(horizontal="center", vertical="center")
thin = Border(left=Side(style="thin"), right=Side(style="thin"),
              top=Side(style="thin"), bottom=Side(style="thin"))

headers = ["ID", "Filename", "Category", "Transcription (Whisper)", "Community Known Text", "Status", "Duration (s)"]
widths = [8, 12, 28, 80, 80, 18, 12]

for i, (h, w) in enumerate(zip(headers, widths), 1):
    cell = ws.cell(row=1, column=i, value=h)
    cell.font = h_font
    cell.fill = h_fill
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin
    ws.column_dimensions[chr(64+i)].width = w

row = 2
for sid_str, data in sorted(transcriptions.items(), key=lambda x: int(x[0])):
    sid = int(sid_str)
    fname = data['filename']
    whisper_text = data['transcription']
    no_speech = float(data['no_speech_prob'])
    duration = float(data['duration'])
    community_text = community_known.get(sid, "")
    category = categorize(sid, whisper_text if whisper_text else "")

    if sid in community_known:
        status = "Known (Community)"
    elif no_speech > 0.4:
        status = "Sound Effect"
    else:
        status = "NEW - Undocumented"

    # Special overrides for known sound effects
    if sid == 0:
        whisper_text = "[Startup chime]"
        category = "Sound Effect"
        status = "Known (Community)"
    elif sid == 200:
        whisper_text = "[Shutdown chime]"
        category = "Sound Effect"
        status = "Known (Community)"
    elif sid == 274:
        whisper_text = "[Notification ding]"
        category = "Sound Effect"
        status = "Known (Community)"
    elif sid == 488:
        whisper_text = "[Silent / empty]"
        category = "Sound Effect"
        status = "Sound Effect"
    elif sid == 436:
        whisper_text = "[Sound effect / jingle]"
        category = "Sound Effect"
        status = "Sound Effect"
    elif sid == 684:
        whisper_text = "[Animal sound - short call/bark]"
        category = "Sound Effect / Animal Sound"
        status = "Sound Effect"
    elif sid == 685:
        whisper_text = "[Animal sound - barking/calling]"
        category = "Sound Effect / Animal Sound"
        status = "Sound Effect"
    elif sid == 686:
        whisper_text = "[Silent / empty]"
        category = "Sound Effect / Animal Sound"
        status = "Sound Effect"
    elif sid == 687:
        whisper_text = "[Animal sound / effect]"
        category = "Sound Effect / Animal Sound"
        status = "Sound Effect"
    elif sid == 688:
        whisper_text = "[Animal sound / extended effect]"
        category = "Sound Effect / Animal Sound"
        status = "Sound Effect"

    ws.cell(row=row, column=1, value=sid).font = normal_font
    ws.cell(row=row, column=1).alignment = center
    ws.cell(row=row, column=2, value=fname).font = normal_font
    ws.cell(row=row, column=2).alignment = center
    ws.cell(row=row, column=3, value=category).font = normal_font
    ws.cell(row=row, column=4, value=whisper_text).font = normal_font
    ws.cell(row=row, column=4).alignment = wrap
    ws.cell(row=row, column=5, value=community_text).font = normal_font
    ws.cell(row=row, column=5).alignment = wrap
    ws.cell(row=row, column=6, value=status).font = bold_font
    ws.cell(row=row, column=6).alignment = center
    ws.cell(row=row, column=7, value=duration).font = normal_font
    ws.cell(row=row, column=7).alignment = center

    for col in range(1, 8):
        ws.cell(row=row, column=col).border = thin

    # Color coding
    if "NEW" in status:
        for col in range(1, 8):
            ws.cell(row=row, column=col).fill = new_fill
    elif "Sound Effect" in status:
        for col in range(1, 8):
            ws.cell(row=row, column=col).fill = effect_fill

    row += 1

# Freeze and filter
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:G{row-1}"

# Summary sheet
ws2 = wb.create_sheet("Summary")
ws2.column_dimensions['A'].width = 35
ws2.column_dimensions['B'].width = 15

total = len(transcriptions)
known_count = sum(1 for s in transcriptions if int(s) in community_known)
new_count = total - known_count
sound_effects = sum(1 for s in transcriptions.values() if float(s['no_speech_prob']) > 0.4)

stats = [
    ("Total sound files", total),
    ("Previously documented (community)", known_count),
    ("NEW / Undocumented sounds", new_count),
    ("Sound effects (non-speech)", sound_effects),
    ("Voice prompts (speech)", total - sound_effects),
    ("Battery level announcements (526-626)", 101),
    ("Room-specific cleaning commands (492-507)", 16),
    ("Voice assistant tutorials (641-648+)", 10),
    ("ID range", "0 - 694"),
]

ws2.cell(row=1, column=1, value="Dreame X40 Ultra Sound Pack - Summary").font = Font(bold=True, size=14)
ws2.cell(row=2, column=1, value="Source: Official Dreame EN voice pack (ZH language file)").font = Font(size=10, italic=True)
ws2.cell(row=3, column=1, value="Transcribed with OpenAI Whisper (base model)").font = Font(size=10, italic=True)

for i, (label, val) in enumerate(stats, 5):
    ws2.cell(row=i, column=1, value=label).font = Font(bold=True, size=11)
    ws2.cell(row=i, column=2, value=val).font = Font(size=11)

ws2.cell(row=15, column=1, value="Color Legend:").font = Font(bold=True, size=11)
ws2.cell(row=16, column=1, value="Green = NEW / Undocumented (not in community lists)")
ws2.cell(row=16, column=1).fill = new_fill
ws2.cell(row=17, column=1, value="Orange = Sound Effect / Animal Sound (non-speech)")
ws2.cell(row=17, column=1).fill = effect_fill

output = r"D:\claude code\glados\Dreame_X40_Ultra_Complete_Sounds.xlsx"
wb.save(output)
print(f"Saved {total} entries to {output}")
print(f"  Known: {known_count}, New: {new_count}")
